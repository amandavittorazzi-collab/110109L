VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmAjustaM3 
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "AjustaM3"
   ClientHeight    =   6375
   ClientLeft      =   45
   ClientTop       =   345
   ClientWidth     =   11475
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame0 
      Height          =   6375
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11475
      Begin TabDlg.SSTab TabNavegacao 
         Height          =   6195
         Left            =   100
         TabIndex        =   1
         Top             =   120
         Width           =   11295
         _ExtentX        =   19923
         _ExtentY        =   10927
         _Version        =   393216
         Tabs            =   6
         TabsPerRow      =   6
         TabHeight       =   520
         TabCaption(0)   =   "1"
         TabPicture(0)   =   "FrmAjustaM3.frx":0000
         Tab(0).ControlEnabled=   -1  'True
         Tab(0).Control(0)=   "Frame1"
         Tab(0).Control(0).Enabled=   0   'False
         Tab(0).ControlCount=   1
         TabCaption(1)   =   "2"
         TabPicture(1)   =   "FrmAjustaM3.frx":001C
         Tab(1).ControlEnabled=   0   'False
         Tab(1).Control(0)=   "Frame2"
         Tab(1).Control(0).Enabled=   0   'False
         Tab(1).ControlCount=   1
         TabCaption(2)   =   "3"
         TabPicture(2)   =   "FrmAjustaM3.frx":0038
         Tab(2).ControlEnabled=   0   'False
         Tab(2).Control(0)=   "Frame3"
         Tab(2).Control(0).Enabled=   0   'False
         Tab(2).ControlCount=   1
         TabCaption(3)   =   "4"
         TabPicture(3)   =   "FrmAjustaM3.frx":0054
         Tab(3).ControlEnabled=   0   'False
         Tab(3).Control(0)=   "Frame4"
         Tab(3).Control(0).Enabled=   0   'False
         Tab(3).ControlCount=   1
         TabCaption(4)   =   "5"
         TabPicture(4)   =   "FrmAjustaM3.frx":0070
         Tab(4).ControlEnabled=   0   'False
         Tab(4).Control(0)=   "Frame5"
         Tab(4).Control(0).Enabled=   0   'False
         Tab(4).ControlCount=   1
         TabCaption(5)   =   "6"
         TabPicture(5)   =   "FrmAjustaM3.frx":008C
         Tab(5).ControlEnabled=   0   'False
         Tab(5).Control(0)=   "Frame6"
         Tab(5).Control(0).Enabled=   0   'False
         Tab(5).ControlCount=   1
         Begin VB.Frame Frame6 
            Height          =   5625
            Left            =   -74850
            TabIndex        =   13
            Top             =   450
            Width           =   10995
            Begin VB.CommandButton CmdAjustarGems 
               Caption         =   "Ajustar"
               Height          =   735
               Left            =   3510
               TabIndex        =   39
               Top             =   4500
               Width           =   3765
            End
            Begin VB.Label Label14 
               Alignment       =   2  'Center
               Caption         =   "Ajuste dos  Movimentos Analiticos e Gems de Inventário baseado na LivEstMovimentoItem"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   18
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1300
               Left            =   1620
               TabIndex        =   38
               Top             =   900
               Width           =   7335
            End
            Begin VB.Label Label5 
               Alignment       =   2  'Center
               BackColor       =   &H8000000D&
               Caption         =   "6 - DESCARREGA VALORES DOS SALDOS AJUSTADOS"
               ForeColor       =   &H8000000E&
               Height          =   220
               Left            =   60
               TabIndex        =   25
               Top             =   180
               Width           =   10875
            End
         End
         Begin VB.Frame Frame5 
            Height          =   5625
            Left            =   -74850
            TabIndex        =   12
            Top             =   450
            Width           =   10995
            Begin VB.CommandButton CmdAjustar 
               Caption         =   "Ajustar"
               Height          =   735
               Left            =   3510
               TabIndex        =   24
               Top             =   4500
               Width           =   3765
            End
            Begin VB.TextBox TxtDesejado 
               Alignment       =   1  'Right Justify
               Height          =   315
               Left            =   6500
               TabIndex        =   23
               Top             =   3120
               Width           =   2200
            End
            Begin VB.CommandButton CmdBuscar 
               Caption         =   "Buscar Valores Apurados"
               Height          =   645
               Left            =   2070
               TabIndex        =   19
               Top             =   2160
               Width           =   2175
            End
            Begin VB.Label Label13 
               AutoSize        =   -1  'True
               Caption         =   "Valor Desejado :"
               Height          =   195
               Left            =   5000
               TabIndex        =   22
               Top             =   3180
               Width           =   1170
            End
            Begin VB.Label LblApurado 
               Alignment       =   1  'Right Justify
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               Height          =   315
               Left            =   6500
               TabIndex        =   21
               Top             =   2340
               Width           =   2205
            End
            Begin VB.Label Label12 
               AutoSize        =   -1  'True
               Caption         =   "Valor Apurado :"
               Height          =   195
               Left            =   5000
               TabIndex        =   20
               Top             =   2370
               Width           =   1095
            End
            Begin VB.Label Label10 
               Alignment       =   2  'Center
               Caption         =   "Calculo  e distribuição dos valores de estoques"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   18
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   945
               Left            =   1620
               TabIndex        =   18
               Top             =   900
               Width           =   7335
            End
            Begin VB.Label Label4 
               Alignment       =   2  'Center
               BackColor       =   &H8000000D&
               Caption         =   "5 - AJUSTA VALOR DO SALDO DOS ESTOQUES"
               ForeColor       =   &H8000000E&
               Height          =   220
               Left            =   60
               TabIndex        =   17
               Top             =   180
               Width           =   10875
            End
         End
         Begin VB.Frame Frame4 
            Height          =   5625
            Left            =   -74850
            TabIndex        =   11
            Top             =   450
            Width           =   10995
            Begin VB.CommandButton CmdEfetivarGems 
               Caption         =   "Efetivar o Registro"
               Height          =   735
               Left            =   3510
               TabIndex        =   36
               Top             =   4500
               Width           =   3765
            End
            Begin VBUProgressBarControl.VBUProgress Termometro2 
               Height          =   465
               Left            =   600
               Top             =   3600
               Visible         =   0   'False
               Width           =   9915
               _ExtentX        =   17489
               _ExtentY        =   820
               ForeColor       =   -2147483639
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               FillColor       =   192
               Picture         =   "FrmAjustaM3.frx":00A8
               FillStyle       =   1
               Value           =   50
            End
            Begin VB.Label LblMens 
               Alignment       =   2  'Center
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   18
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000C0&
               Height          =   465
               Index           =   3
               Left            =   600
               TabIndex        =   37
               Top             =   3090
               Width           =   9915
            End
            Begin VB.Label LblEmpresa 
               Alignment       =   2  'Center
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   18
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   465
               Index           =   3
               Left            =   600
               TabIndex        =   35
               Top             =   1980
               Width           =   9915
            End
            Begin VB.Label Label9 
               Alignment       =   2  'Center
               Caption         =   "Efetivar a  Gems de Registro de Inventário"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   18
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   945
               Left            =   1620
               TabIndex        =   34
               Top             =   900
               Width           =   7335
            End
            Begin VB.Label Label3 
               Alignment       =   2  'Center
               BackColor       =   &H8000000D&
               Caption         =   "4 - EFETIVAÇÃO DA GEMS DE INVENTÁRIO"
               ForeColor       =   &H8000000E&
               Height          =   220
               Left            =   60
               TabIndex        =   16
               Top             =   180
               Width           =   10875
            End
         End
         Begin VB.Frame Frame3 
            Height          =   5625
            Left            =   -74850
            TabIndex        =   10
            Top             =   450
            Width           =   10995
            Begin VBUProgressBarControl.VBUProgress Termometro 
               Height          =   465
               Left            =   600
               Top             =   3600
               Visible         =   0   'False
               Width           =   9915
               _ExtentX        =   17489
               _ExtentY        =   820
               ForeColor       =   -2147483639
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               FillColor       =   192
               Picture         =   "FrmAjustaM3.frx":00C4
               FillStyle       =   1
               Value           =   50
            End
            Begin VB.CommandButton CmdGerarGems 
               Caption         =   "Gerar o Registro"
               Height          =   735
               Left            =   3510
               TabIndex        =   30
               Top             =   4500
               Width           =   3765
            End
            Begin VB.Label Label11 
               Alignment       =   2  'Center
               Caption         =   "Gerar Gems de Registro de Inventário"
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   18
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   945
               Left            =   1620
               TabIndex        =   33
               Top             =   900
               Width           =   7335
            End
            Begin VB.Label LblEmpresa 
               Alignment       =   2  'Center
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   18
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   465
               Index           =   2
               Left            =   600
               TabIndex        =   32
               Top             =   1980
               Width           =   9915
            End
            Begin VB.Label LblMens 
               Alignment       =   2  'Center
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   18
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000C0&
               Height          =   465
               Index           =   2
               Left            =   600
               TabIndex        =   31
               Top             =   3090
               Width           =   9915
            End
            Begin VB.Label Label2 
               Alignment       =   2  'Center
               BackColor       =   &H8000000D&
               Caption         =   "3 - GERA GEMS DE INVENTÁRIO"
               ForeColor       =   &H8000000E&
               Height          =   220
               Left            =   60
               TabIndex        =   15
               Top             =   180
               Width           =   10875
            End
         End
         Begin VB.Frame Frame2 
            Height          =   5625
            Left            =   -74850
            TabIndex        =   9
            Top             =   450
            Width           =   10995
            Begin VB.CommandButton CmdGerarInventario 
               Caption         =   "Gerar novo Registro"
               Height          =   735
               Left            =   3510
               TabIndex        =   28
               Top             =   4500
               Width           =   3765
            End
            Begin VB.Label LblMens 
               Alignment       =   2  'Center
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   18
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000C0&
               Height          =   465
               Index           =   1
               Left            =   600
               TabIndex        =   29
               Top             =   3090
               Width           =   9915
            End
            Begin VB.Label LblEmpresa 
               Alignment       =   2  'Center
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   18
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   465
               Index           =   1
               Left            =   600
               TabIndex        =   27
               Top             =   1980
               Width           =   9915
            End
            Begin VB.Label Label8 
               Alignment       =   2  'Center
               Caption         =   "Gerar Registro de Inventário baseado nos resultados do movimento "
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   18
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   945
               Left            =   1620
               TabIndex        =   26
               Top             =   900
               Width           =   7335
            End
            Begin VB.Label Label1 
               Alignment       =   2  'Center
               BackColor       =   &H8000000D&
               Caption         =   "2 - GERA REGISTRO DE INVENTÁRIO"
               ForeColor       =   &H8000000E&
               Height          =   220
               Left            =   60
               TabIndex        =   14
               Top             =   180
               Width           =   10875
            End
         End
         Begin VB.Frame Frame1 
            Height          =   5625
            Left            =   150
            TabIndex        =   2
            Top             =   450
            Width           =   10995
            Begin VB.TextBox TxtData 
               Alignment       =   2  'Center
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   360
               Left            =   4050
               TabIndex        =   8
               Top             =   2535
               Width           =   2350
            End
            Begin VB.ComboBox TxtCodigo 
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   360
               Left            =   4050
               TabIndex        =   5
               Text            =   "Combo1"
               Top             =   1935
               Width           =   645
            End
            Begin VB.Label LblMsnExec 
               Alignment       =   2  'Center
               Caption         =   "EXECUTE SEMPRE NA SEQUENCIA DE ABAS (DE 1 A 6)  NÃO EXECUTE A PROXIMA SEM ANTES TER EXECUTADA A ANTERIOR"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   14.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FF00FF&
               Height          =   765
               Left            =   570
               TabIndex        =   41
               Top             =   3990
               Width           =   9915
            End
            Begin VB.Label LblVer 
               Alignment       =   2  'Center
               AutoSize        =   -1  'True
               BackColor       =   &H00C0FFFF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "28/09/2021 11:43:51"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000FF&
               Height          =   345
               Left            =   8505
               TabIndex        =   40
               Top             =   5190
               Width           =   2310
            End
            Begin VB.Label Label7 
               AutoSize        =   -1  'True
               Caption         =   "&Data :"
               Height          =   195
               Left            =   3150
               TabIndex        =   7
               Top             =   2640
               Width           =   435
            End
            Begin VB.Label Label6 
               AutoSize        =   -1  'True
               Caption         =   "&Empresa :"
               Height          =   195
               Left            =   3120
               TabIndex        =   4
               Top             =   1980
               Width           =   705
            End
            Begin VB.Label LblFantasia 
               BackColor       =   &H80000005&
               BorderStyle     =   1  'Fixed Single
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   315
               Left            =   4710
               TabIndex        =   6
               Top             =   1935
               Width           =   1680
            End
            Begin VB.Label LblTitulo 
               Alignment       =   2  'Center
               BackColor       =   &H8000000D&
               Caption         =   "1 - SELECIONAR EMPRESA E DATA"
               ForeColor       =   &H8000000E&
               Height          =   225
               Left            =   60
               TabIndex        =   3
               Top             =   180
               Width           =   10875
            End
         End
      End
   End
End
Attribute VB_Name = "FrmAjustaM3"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    Move (Screen.Width - Width) / 2, (Screen.Height - Height) / 2 - 180
    SQL = " SELECT Codigo FROM CadEmpresa "
    SQL = SQL + " ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        TxtCodigo.AddItem (TblCons("Codigo"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    
    SQL = " SELECT * FROM LivAjustaM3Obs"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '******************************************************************************************************
    TxtData = Format(MDataUlt(TblCons("Data")), "DD/MM/YYYY")
    TxtCodigo = MNull(TblCons("Empresa"))
    '******************************************************************************************************
    LblMens(1) = MNull(TblCons("MENS_1"))
    LblMens(2) = MNull(TblCons("MENS_2"))
    LblMens(3) = MNull(TblCons("MENS_3"))
    '******************************************************************************************************
    SQL = " SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblCadEmpresa = AbreTabela.SqlSELECT(SQL)
    If Not (TblCadEmpresa.EOF) Then
        LblFantasia.Caption = TblWorkEmp("Fantasia")
    End If
    Set TblCadEmpresa = Nothing
    LblEmpresa(1) = TxtCodigo + "-" + LblFantasia + " " + TxtData
    LblEmpresa(2) = TxtCodigo + "-" + LblFantasia + " " + TxtData
    LblEmpresa(3) = TxtCodigo + "-" + LblFantasia + " " + TxtData
    AjustaWorkEmp
    Screen.MousePointer = 0
    TabNavegacao.Tab = 0
    Me.Show: DoEvents
    TabNavegacao.Tab = 0
End Sub
Private Sub TabNavegacao_Click(PreviousTab As Integer)
    If TabNavegacao.Tab = 0 Then
        TxtCodigo.SetFocus
        Exit Sub
    End If
End Sub
Private Sub CmdGerarInventario_Click()
''        '****************************************************************************************************************************
''        Me.Hide
''        Msg = MsgBox("Deseja Realmente Gerar a Registro de Inventário ???", vbQuestion + vbYesNo + vbDefaultButton1, "Atenção !!!")
''        If Msg = vbNo Then Exit Sub
''        Me.Show
''        DoEvents
''        '****************************************************************************************************************************
        '******************************************************************************************************
        Screen.MousePointer = vbHourglass
        '******************************************************************************************************
        LblMens(1) = "Selecionando LivCadEmpresa": DoEvents
        '******************************************************************************************************
        SQL = "SELECT * FROM LivCadEmpresa"
        SQL = SQL + " WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
        Set TblLivCadEmp = AbreTabela.SqlSELECT(SQL)
        '******************************************************************************************************
        LblMens(1) = "Verificando Existencia de Registros LivEstMovimento": DoEvents
        '******************************************************************************************************
        SQL = " SELECT COUNT(*) FROM LivEstMovimento" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TxtCodigo) + Chr(13)
        SQL = SQL + " AND   Data =" + MSqlDat(TxtData) + Chr(13)
        SQL = SQL + " AND   Tipo =" + MSqlStr("INVENTARIO")
        Set TblConsEstInv = AbreTabela.SqlSELECT(SQL)
        If TblConsEstInv(0) = 1 Then
               '***********************************************************************************************
               Screen.MousePointer = 0
               '***********************************************************************************************
               Set TblConsEstInv = Nothing
               Exit Sub
        End If
        Set TblConsInv = Nothing
'''        '******************************************************************************************************
'''        '******************************************************************************************************
'''        LblMens(1) = "Verificando Existencia de Registros LivEstMovimento": DoEvents
'''        '******************************************************************************************************
'''        SQL = " SELECT COUNT(*) FROM LivEstMovimento" + Chr(13)
'''        SQL = SQL + " WHERE Empresa = " + MSqlStr(TxtCodigo) + Chr(13)
'''        SQL = SQL + " AND   Data =" + MsqlDat(TxtData) + Chr(13)
'''        SQL = SQL + " AND   Tipo =" + MSqlStr("INVENTARIO")
'''        Set TblConsEstInv = AbreTabela.SqlSELECT(SQL)
'''        If TblConsEstInv(0) <> 0 Then
'''            SQL = " SELECT COUNT(*) FROM LivEstInv" + Chr(13)
'''            SQL = SQL + " WHERE Empresa = " + MSqlStr(TxtCodigo) + Chr(13)
'''            SQL = SQL + " AND   Data =" + MsqlDat(TxtData) + Chr(13)
'''            Set TblCInv = AbreTabela.SqlSELECT(SQL)
'''            If TblConsEstInv(0) <> 0 Then
'''               Set TblConsEstInv = Nothing
'''               Set TblConsInv = Nothing
'''               Exit Sub
'''               '***********************************************************************************************
'''               Screen.MousePointer = 0
'''               '***********************************************************************************************
'''            End If
'''        End If
'''        Set TblConsEstInv = Nothing
'''        Set TblConsInv = Nothing
'''        '******************************************************************************************************
        Dti = MDataPri(TxtData)
        Dtf = MDataUlt(TxtData)
        '******************************************************************************************************
        LblMens(1) = "Excluindo Registros Existentes - LivEstInvItem": DoEvents
        '******************************************************************************************************
        SQL = " DELETE LivEstInvItem " + Chr(13)
        SQL = SQL + " WHERE Registro IN (SELECT Registro FROM LivEstInv " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TxtCodigo) + Chr(13)
        SQL = SQL + "                    AND   Data " + MSqlDatBt(Dti, Dtf) + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '******************************************************************************************************
        LblMens(1) = "Excluindo Registros Existentes - LivEstInv": DoEvents
        '******************************************************************************************************
        SQL = " DELETE LivEstInv" + Chr(13)
        SQL = SQL + " WHERE Registro IN (SELECT Registro FROM LivEstInv " + Chr(13)
        SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TxtCodigo) + Chr(13)
        SQL = SQL + "                    AND   Data " + MSqlDatBt(Dti, Dtf) + Chr(13)
        SQL = SQL + "                    )"
        AbreTabela.SqlSELECT (SQL)
        '******************************************************************************************************
        LblMens(1) = "Analisando Registros Positivos - LivEstMovimento": DoEvents
        '******************************************************************************************************
        SQL = " SELECT COUNT(*) FROM LivEstMovimento " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TxtCodigo) + Chr(13)
        SQL = SQL + " AND (Produto,TO_CHAR(Data,'RRRRMMDD')||Registro) IN (SELECT Produto,MAX(TO_CHAR(Data,'RRRRMMDD')||Registro)" + Chr(13)
        SQL = SQL + "                                                      FROM  LivEstMovimento" + Chr(13)
        SQL = SQL + "                                                      WHERE Empresa = " + MSqlStr(TxtCodigo) + Chr(13)
        SQL = SQL + "                                                      AND   Data <=" + MSqlDat(Dtf) + Chr(13)
        SQL = SQL + "                                                      AND   (Empresa,Produto) NOT IN (SELECT Empresa,Codigo From LivEstMixFiscal " + Chr(13)
        SQL = SQL + "                                                                                      WHERE MesAno = " + MSqlStr(Format(Dtf, "MMYY")) + Chr(13)
        SQL = SQL + "                                                                                      AND Empresa = " + MSqlStr(TxtCodigo) + " )" + Chr(13)
        SQL = SQL + "                                                      GROUP BY Produto" + Chr(13)
        SQL = SQL + "                                                      )" + Chr(13)
        SQL = SQL + " AND Final>0 " + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) = 0 Then
            '******************************************************************************************************
            Screen.MousePointer = 0
            '******************************************************************************************************
            LblMens(1) = "Não há movimento para esta Empresa nesta Data": DoEvents
            LblMens(2) = ""
            AjustaM3Obs
            '******************************************************************************************************
          Exit Sub
        End If
        '******************************************************************************************************
        LblMens(1) = "Selecionando Novo Registro - LivEstInv": DoEvents
        '******************************************************************************************************
        SQL = "SELECT NVL(Max(Registro),0) + 1 AS Registro FROM LivEstInv"
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TxtCodigo)
        Set TblLivEstInv = AbreTabela.SqlSELECT(SQL)
        If IsNull(TblLivEstInv("Registro")) Then
            Registro = TxtCodigo + "000000"
        Else
            Registro = CStr(Val(TblLivEstInv("Registro")))
        End If
        Set TblLivEstInv = Nothing
        Registro = TxtCodigo + MFormat(Registro, "######")
        Set TblLivEstInv = Nothing
        '******************************************************************************************************
        LblMens(1) = "Incluindo Novo Registro - LivEstInv": DoEvents
        '******************************************************************************************************
        SQL = "INSERT INTO LivEstInv(" + Chr(13)
        SQL = SQL + "Registro," + Chr(13)
        SQL = SQL + "Data," + Chr(13)
        SQL = SQL + "Empresa," + Chr(13)
        SQL = SQL + "Observacao," + Chr(13)
        SQL = SQL + "RegFiscal," + Chr(13)
        SQL = SQL + "GemsOK)" + Chr(13)
        SQL = SQL + "VALUES (" + Chr(13)
        SQL = SQL + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + MSqlDat(Dtf) + "," + Chr(13)
        SQL = SQL + MSqlStr(TxtCodigo) + "," + Chr(13)
        SQL = SQL + MSqlStr("GERADO BASE AJUSTE M3") + "," + Chr(13)
        SQL = SQL + MSqlStr("") + "," + Chr(13)
        SQL = SQL + MSqlStr("") + Chr(13)
        SQL = SQL + " )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '******************************************************************************************************
        LblMens(1) = "Incluindo Novo Registro - LivEstInvItem": DoEvents
        '******************************************************************************************************
        SQL = " INSERT INTO" + Chr(13)
        SQL = SQL + " LivEstInvItem (" + Chr(13)
        SQL = SQL + "                  Registro," + Chr(13)
        SQL = SQL + "                  Produto," + Chr(13)
        SQL = SQL + "                  Quantidade," + Chr(13)
        SQL = SQL + "                  Unitario," + Chr(13)
        SQL = SQL + "                  Total" + Chr(13)
        SQL = SQL + "                 )" + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + MSqlStr(Registro) + "," + Chr(13)
        SQL = SQL + " Produto," + Chr(13)
        SQL = SQL + " Final AS Quantidade," + Chr(13)
        If TblLivCadEmp("GerarEstoqueFiscalBrt") = "X" Then
            SQL = SQL + "(FinalTotal / (1-((FC_ICMS(Produto," + MSqlDat(Dtf) + ") + FC_PIS(Produto," + MSqlDat(Dtf) + ") + FC_COFINS(Produto," + MSqlDat(Dtf) + "))/100)))/Final AS Unitario," + Chr(13)
            SQL = SQL + "(FinalTotal / (1-((FC_ICMS(Produto," + MSqlDat(Dtf) + ") + FC_PIS(Produto," + MSqlDat(Dtf) + ") + FC_COFINS(Produto," + MSqlDat(Dtf) + "))/100))) AS Total" + Chr(13)
        Else
            SQL = SQL + " FinalCm AS Unitario," + Chr(13)
            SQL = SQL + " FinalTotal AS Total" + Chr(13)
        End If
        SQL = SQL + " FROM LivEstMovimento" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TxtCodigo) + Chr(13)
        SQL = SQL + " AND (Produto,TO_CHAR(Data,'RRRRMMDD')||Registro) IN (SELECT Produto,MAX(TO_CHAR(Data,'RRRRMMDD')||Registro)" + Chr(13)
        SQL = SQL + "                                 FROM  LivEstMovimento" + Chr(13)
        SQL = SQL + "                                 WHERE Empresa = " + MSqlStr(TxtCodigo) + Chr(13)
        SQL = SQL + "                                 AND   Data <=" + MSqlDat(Dtf) + Chr(13)
        SQL = SQL + "                                 AND   (Empresa,Produto) NOT IN (SELECT Empresa,Codigo From LivEstMixFiscal " + Chr(13)
        SQL = SQL + "                                                                 WHERE MesAno = " + MSqlStr(Format(Dtf, "MMYY")) + Chr(13)
        SQL = SQL + "                                                                 AND Empresa = " + MSqlStr(TxtCodigo) + " )" + Chr(13)
        SQL = SQL + "                                 GROUP BY Produto" + Chr(13)
        SQL = SQL + "                                )" + Chr(13)
        SQL = SQL + " AND Final>0 " + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '******************************************************************************************************
        Set TblLivCadEmp = Nothing
        '******************************************************************************************************
        LblMens(1) = "Ultimo Registro Gerado : " + Registro: DoEvents
        LblMens(2) = "Registro : " + Registro: DoEvents
        '******************************************************************************************************
        AjustaM3Obs
        '******************************************************************************************************
        Screen.MousePointer = 0
        '******************************************************************************************************
        MsgBox "Sucesso !!!", vbInformation, "Atenção !!!"
End Sub
Private Sub CmdGerarGems_Click()
    Dim CnpjEmp As String
    If LblMens(2) = "" Then Exit Sub
    '****************************************************************************************************************************
    Mens2 = LblMens(2)
    '****************************************************************************************************************************
    Me.Hide
    Msg = MsgBox("Deseja Realmente Gerar a Gems de Inventário ???", vbQuestion + vbYesNo + vbDefaultButton1, "Atenção !!!")
    If Msg = vbNo Then Unload Me: Exit Sub
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    Dim RegistroInventario  As String
    RegistroInventario = Right(LblMens(2), 8)
    '****************************************************************************************************************************
Gerar:
    Dim AplicacaoCC(999) As String
    Dim AplicacaoVr(999) As Double
    Dim Mult As Boolean
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    '****************************************************************************************************************************
    LblMens(2) = "Verificar se já Existe Gems de Inventário": DoEvents
    '****************************************************************************************************************************
    SQL = "SELECT Registro  FROM EstGems " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + AspTip + TxtCodigo + AspTip + Chr(13)
    SQL = SQL + " AND   TipoMovimento = " + AspTip + "777" + AspTip + Chr(13)
    SQL = SQL + " AND   TipoGems = " + MSqlStr("5") + Chr(13)
    SQL = SQL + " AND   Data = " + MSqlDat(TxtData)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        '************************************************************************************************************************
        LblMens(2) = "Excluindo Gems de Inventário já Existente": DoEvents
        '************************************************************************************************************************
        SQL = "DELETE EstGemsFiscais WHERE Registro = " + MSqlStr(TblCons("Registro"))
        AbreTabela.SqlSELECT (SQL)
        SQL = "DELETE EstGemsPagar WHERE Registro = " + MSqlStr(TblCons("Registro"))
        AbreTabela.SqlSELECT (SQL)
        SQL = "DELETE EstGemsAplicacao WHERE Registro = " + MSqlStr(TblCons("Registro"))
        AbreTabela.SqlSELECT (SQL)
        SQL = "DELETE EstGemsItem WHERE Registro = " + MSqlStr(TblCons("Registro"))
        AbreTabela.SqlSELECT (SQL)
        SQL = "DELETE EstGems WHERE Registro = " + MSqlStr(TblCons("Registro"))
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************************
    LblMens(2) = "Analisando Registro de Inventário": DoEvents
    '****************************************************************************************************************************
    Quantidade = 0
    CUSTO = 0: CustoTotal = 0
    AplicacaoTT = 0: AcTipo = ""
    For A = 1 To 999: AplicacaoCC(A) = "": AplicacaoVr(A) = 0: Next A
    '****************************************************************************************************************************
    SQL = " SELECT * FROM LivEstInvItem WHERE Registro = " + MSqlStr(RegistroInventario) + " ORDER BY Produto"
    '****************************************************************************************************************************
    GoSub GeraHead
    '****************************************************************************************************************************
    LblMens(2) = "Incluindo Gems " + Registro: DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT * FROM LivEstInvItem WHERE Registro = " + MSqlStr(RegistroInventario) + " ORDER BY Produto"
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    Set TblConsPro = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    LblMens(2) = "Incluindo Items da Gems " + Registro: DoEvents
    '****************************************************************************************************************************
    If Not (TblConsPro.EOF) Then
        TblConsPro.MoveFirst
        While Not (TblConsPro.EOF)
            Produto = TblConsPro("Produto")
            Quantidade = TblConsPro("Quantidade")
            CUSTO = TblConsPro("Unitario")
            CustoTotal = TblConsPro("Total")
            GoSub GeraProduto
            Termometro.Value = Termometro.Value + 1: DoEvents
            TblConsPro.MoveNext
        Wend
    End If
    '****************************************************************************************************************************
    GoSub GeraAplicacao
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Max
    Set TblConsPro = Nothing
    '****************************************************************************************************************************
    SQL = " UPDATE LivEstInv SET GemsOk = 'X' WHERE Registro = " + MSqlStr(RegistroInventario)
    AbreTabela.SqlSELECT (SQL)
    Termometro.Visible = False
    '****************************************************************************************************************************
    '******************************************************************************************************
    LblMens(1) = "Ultimo Registro Gerado : " + Registro: DoEvents
    LblMens(2) = Mens2
    '****************************************************************************************************************************
    LblMens(3) = "Efetivar " + Mens2: DoEvents
    '******************************************************************************************************
    AjustaM3Obs
    '******************************************************************************************************
    MsgBox "Sucesso !!!", vbInformation, "Atenção !!!"
    Exit Sub
GeraHead:
    '****************************************************************************************************************************
    '********************************************* HEAD GEMS ********************************************************************
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    TipoGems = "5"
    EmpresaSaida = TxtCodigo
    EmpresaEntrada = TxtCodigo
    Pedido = ""
    Data = TxtData
    Documento = Format(TxtData, "DDMMYY")
    DocumentoEspecie = "RQ"
    DocumentoSerie = ""
    DocumentoData = TxtData
    '****************************************************************************************************************************
    SQL = "SELECT Cnpj FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    CnpjEmp = TblCons("Cnpj")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Codigo FROM CadFornecedor WHERE CnpjCpf = " + AspTip + CnpjEmp + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    DocumentoEmitente = TblCons("Codigo")
    Set TblCons = Nothing
    Prazo = ""
    TipoMovimento = "777"
    Cfop = "0000"
    Ipi = ""
    Icms = ""
    SegFrete = ""
    Desconto = ""
    BaseIpi = ""
    BaseIcms = ""
    ValorContabil = ""
    ValorTotal = ""
    Aplicacao = ""
    Observacao = "GERADO BASE LIVESTINV REG :" + RegistroInventario
    UsuarioCadatro = UsuarioOracle
    UsuarioContabil = ""
    FreteItem = ""
    FreteAliquota = ""
    DescontoItem = ""
    UsuarioCadastro = UsuarioOracle
    UsuarioContabil = UsuarioOracle
    UsuarioProduto = UsuarioOracle
    UsuarioAplicacao = UsuarioOracle
    UsuarioPagar = ""
    UsuarioFiscal = ""
    '****************************************************************************************************************************
    SQL = " SELECT Linner.EstGems_Seq.NEXTVAL AS Reg FROM DUAL"
    Set TblEstGems = AbreTabela.SqlSELECT(SQL)
    Registro = EmpresaSaida + PFormat(TblEstGems("Reg"), "##############")
    Set TblEstGems = Nothing
    '****************************************************************************************************************************
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "################"
    '****************************************************************************************************************************
    '********************************************* CADASTRO 1 *******************************************************************
    '****************************************************************************************************************************
    LblNavegacao = LblNavegacao + " GERANDO GEMS " + Registro: DoEvents
    '****************************************************************************************************************************
    '********************************************* CADASTRO 1 *******************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = TxtData: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = EmpresaSaida: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "TipoGems": CpoTxt(NCpo) = TipoGems: CpoMas(NCpo) = "#"
    NCpo = NCpo + 1: Cpo(NCpo) = "EmpresaEntrada": CpoTxt(NCpo) = EmpresaEntrada: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "EmpresaSaida": CpoTxt(NCpo) = EmpresaSaida: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Pedido": CpoTxt(NCpo) = Pedido: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Prazo": CpoTxt(NCpo) = Prazo: CpoMas(NCpo) = "A30"
    NCpo = NCpo + 1: Cpo(NCpo) = "UsuarioCadastro": CpoTxt(NCpo) = UsuarioCadastro: CpoMas(NCpo) = "A30"
    '****************************************************************************************************************************
    '********************************************* CONTABIL 2 *******************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "Documento": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoSerie": CpoTxt(NCpo) = DocumentoSerie: CpoMas(NCpo) = "A3"
    NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoEspecie": CpoTxt(NCpo) = DocumentoEspecie: CpoMas(NCpo) = "A2"
    If IsNull(DocumentoData) Then DocumentoData = CStr(Format(TblWorkEmp("Data"), "DD/MM/YYYY"))
    NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoData": CpoTxt(NCpo) = DocumentoData: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "DocumentoEmitente": CpoTxt(NCpo) = DocumentoEmitente: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TipoMovimento: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "CFOP": CpoTxt(NCpo) = Cfop: CpoMas(NCpo) = "A4"
    NCpo = NCpo + 1: Cpo(NCpo) = "Ipi": CpoTxt(NCpo) = Ipi: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Icms": CpoTxt(NCpo) = Icms: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "SegFrete": CpoTxt(NCpo) = SegFrete: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Desconto": CpoTxt(NCpo) = Desconto: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaseIpi": CpoTxt(NCpo) = BaseIpi: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcms": CpoTxt(NCpo) = BaseIcms: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorContabil": CpoTxt(NCpo) = ValorContabil: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorTotal": CpoTxt(NCpo) = ValorTotal: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = Observacao: CpoMas(NCpo) = "A255"
    NCpo = NCpo + 1: Cpo(NCpo) = "ContabilCalcular": CpoTxt(NCpo) = "X": CpoMas(NCpo) = "A1"
    '****************************************************************************************************************************
    '********************************************* PRODUTO 3 ********************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "FreteItem": CpoTxt(NCpo) = FreteItem: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "FreteAliquota": CpoTxt(NCpo) = FreteAliquota: CpoMas(NCpo) = "999#"
    NCpo = NCpo + 1: Cpo(NCpo) = "DescontoItem": CpoTxt(NCpo) = DescontoItem: CpoMas(NCpo) = "A1"
    '****************************************************************************************************************************
    '********************************************* APLICACAO 4 ******************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "Aplicacao": CpoTxt(NCpo) = Aplicacao: CpoMas(NCpo) = "A100"
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "ConferidoOk": CpoTxt(NCpo) = "X": CpoMas(NCpo) = "A1"
    '****************************************************************************************************************************
    '********************************************* MULTIUSUARIO *****************************************************************
    '****************************************************************************************************************************
    Mult = False
10
    SQL = "SELECT * FROM EstGems WHERE Registro = " + AspTip + Registro + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Set TblCons = Nothing
        Mult = True
        Registro = CStr(Val(Registro) + 1)
        MascTip = "################": MascCpo = Registro: Mascara: Registro = MascRet
        GoTo 10
    End If
    Set TblCons = Nothing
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
    Arquivo.CommitTrans
    '****************************************************************************************************************************
    Return
GeraProduto:
    '****************************************************************************************************************************
    '********************************************* PRODUTO 3 ********************************************************************
    '****************************************************************************************************************************
    SQL = " INSERT INTO EstGemsItem(" + Chr(13)
    SQL = SQL + " Registro," + Chr(13)
    SQL = SQL + " Produto," + Chr(13)
    SQL = SQL + " Embalagem," + Chr(13)
    SQL = SQL + " Quantidade," + Chr(13)
    SQL = SQL + " Total," + Chr(13)
    SQL = SQL + " IPI," + Chr(13)
    SQL = SQL + " ICMS," + Chr(13)
    SQL = SQL + " SegFrete," + Chr(13)
    SQL = SQL + " Desconto," + Chr(13)
    SQL = SQL + " BaseIPI," + Chr(13)
    SQL = SQL + " BaseICMS," + Chr(13)
    SQL = SQL + " Reducao," + Chr(13)
    SQL = SQL + " Custo," + Chr(13)
    SQL = SQL + " Etiqueta," + Chr(13)
    SQL = SQL + " Estoque)" + Chr(13)
    SQL = SQL + " VALUES(" + Chr(13)
    SQL = SQL + AspTip + Registro + AspTip + "," + Chr(13)
    SQL = SQL + AspTip + Produto + AspTip + "," + Chr(13)
    SQL = SQL + MSqlStr("1") + "," + Chr(13)
    MascTip = "99999999#.###": MascCpo = Quantidade: Mascara
    SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = MVal(Quantidade) * MVal(CUSTO): Mascara
    SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = "0": Mascara
    SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = "0": Mascara
    SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = "0": Mascara
    SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = "0": Mascara
    SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = "0": Mascara
    SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
    MascTip = "99999999#.####": MascCpo = "0": Mascara
    SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
    MascTip = "99999#.####": MascCpo = "0": Mascara
    SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
    MascTip = "99999999#.###": MascCpo = CUSTO: Mascara
    SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
    SQL = SQL + "NULL" + "," + Chr(13)
    SQL = SQL + "NULL" + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Return
GeraAplicacao:
    '****************************************************************************************************************************
    '********************************************* APLICACAO ********************************************************************
    '****************************************************************************************************************************
    If AplicacaoTT = 0 Then Return
    For A = 1 To 999
        If AplicacaoVr(A) <> 0 Then
            SQL = "SELECT Codigo FROM CadCCusto WHERE "
            SQL = SQL + "Referencia = " + AspTip + AplicacaoCC(A) + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            CCusto = TblCons("Codigo")
            Set TblCons = Nothing
            SQL = " INSERT INTO EstGemsAplicacao(" + Chr(13)
            SQL = SQL + " Registro," + Chr(13)
            SQL = SQL + " CCusto ," + Chr(13)
            SQL = SQL + " TipoMovimento ," + Chr(13)
            SQL = SQL + " Valor ," + Chr(13)
            SQL = SQL + " Fator ," + Chr(13)
            SQL = SQL + " Percentual)" + Chr(13)
            SQL = SQL + " VALUES(" + Chr(13)
            SQL = SQL + AspTip + Registro + AspTip + "," + Chr(13)
            SQL = SQL + AspTip + CCusto + AspTip + "," + Chr(13)
            SQL = SQL + MSqlStr(TipoMovimento) + "," + Chr(13)
            MascTip = "99999999#.##": MascCpo = AplicacaoVr(A): Mascara
            SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
            MascTip = "99999999#.##": MascCpo = AplicacaoVr(A) / AplicacaoTT * 100: Mascara
            SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
            SQL = SQL + AspTip + MascRet + AspTip + ")" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        End If
    Next A
    AplicacaoTT = 0
    For A = 1 To 999: AplicacaoCC(A) = "": AplicacaoVr(A) = 0: Next A
    '****************************************************************************************************************************
    Return
End Sub
Private Sub CmdEfetivarGems_Click()
    '****************************************************************************************************************************
    Mens3 = LblMens(3)
    '****************************************************************************************************************************
    Dim GemsInventario As Boolean
    '****************************************************************************************************************************
    GemsInventario = True
    '****************************************************************************************************************************
    '********************************************* EFETIVAR GEMS ****************************************************************
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    '************************************* EXECUÇÃO DA PB INTEGRACAOESTGEM ******************************************************
    '****************************************************************************************************************************
    Arquivo.Close
    Main
    '****************************************************************************************************************************
    LblMens(3) = "Efetivando Gems de Inventario ...": DoEvents
    '****************************************************************************************************************************
    SQL_PB = "IntegracaoEstGem"
    Dim IntegracaoTerceirosNumber As Integer
    Dim GemsInventarioNumber As Integer
    IntegracaoTerceirosNumber = 1
    GemsInventarioNumber = 1
    '****************************************************************************************************************************
    Set Parametro0 = Comando.CreateParameter("ParperIni", adDate, adParamInput)
    Set Parametro1 = Comando.CreateParameter("ParperFim", adDate, adParamInput)
    Set Parametro2 = Comando.CreateParameter("Partransfer", adVarChar, adParamInput, 256)
    Set Parametro3 = Comando.CreateParameter("ParGemsInventario", adInteger, adParamInput, 1)
    Set Parametro4 = Comando.CreateParameter("ParinteGrAcaoTerceiros", adInteger, adParamInput, 1)
    Set Parametro5 = Comando.CreateParameter("ParEmpresa", adVarChar, adParamInput, 256)
     With Comando
        .ActiveConnection = Arquivo
        .CommandText = SQL_PB
        .Parameters.Append Parametro0
        .Parameters.Append Parametro1
        .Parameters.Append Parametro2
        .Parameters.Append Parametro3
        .Parameters.Append Parametro4
        .Parameters.Append Parametro5
        .Parameters(0).Value = CDate(TblWorkEmp("Data"))
        .Parameters(1).Value = CDate(TblWorkEmp("Data"))
        .Parameters(2).Value = ""
        .Parameters(3).Value = GemsInventarioNumber
        .Parameters(4).Value = IntegracaoTerceirosNumber
        .Parameters(5).Value = MNull(TblWorkEmp("Empresa"))
        .CommandType = adCmdStoredProc
        .Execute
    End With
    '****************************************************************************************************************************
    Arquivo.Close
    Main
    '****************************************************************************************************************************
    LblMens(3) = "Selecionando Produtos para Ajustes ...": DoEvents
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivEstMovimentoFlagTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivEstMovimentoFlagTmp AS" + Chr(13)
    SQL = SQL + " SELECT * FROM LivEstMovimentoFlag" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " ORDER BY Produto"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT * FROM LivEstMovimentoFlagTmp" + Chr(13)
    SQL = SQL + " ORDER BY Produto"
    '****************************************************************************************************************************
    Termometro2.Min = 0
    Termometro2.Value = 0
    Termometro2.Max = PSqlCount(SQL)
    Termometro2.Visible = True
    '****************************************************************************************************************************
    Set Parametro1 = Comando.CreateParameter("EMPRESA", adVarChar, adParamInput, 2)
    Set Parametro2 = Comando.CreateParameter("PRODUTO", adVarChar, adParamInput, 7)
    Set Parametro3 = Comando.CreateParameter("DATA", adVarChar, adParamInput, 10)
    SQL_PB = "AjustarEstoque"
    Comando.ActiveConnection = Arquivo
    Comando.CommandText = SQL_PB
    Comando.Parameters.Append Parametro1
    Comando.Parameters.Append Parametro2
    Comando.Parameters.Append Parametro3
    Set TblAjuste = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    LblMens(3) = "Ajustando Saldos do Produto  ... " + TblAjuste("Produto"): DoEvents
    '****************************************************************************************************************************
    If Not (TblAjuste.EOF) Then
        TblAjuste.MoveFirst
        While Not (TblAjuste.EOF)
            '****************************************************************************************************************************
            Termometro2.Value = Termometro2.Value + 1: DoEvents
            '****************************************************************************************************************************
            SQL_PB = "AjustarEstoque"
            With Comando
                .Parameters(0).Value = TblWorkEmp("Empresa")
                .Parameters(1).Value = TblAjuste("Produto")
                .Parameters(2).Value = TblAjuste("Data")
                .CommandType = adCmdStoredProc
                .Execute
            End With
            '****************************************************************************************************************************
            TblAjuste.MoveNext
        Wend
    End If
    '************************************************************************************************************************************
    SQL = " DELETE LivEstMovimentoFlag" + Chr(13)
    SQL = SQL + " WHERE (Empresa,Produto,Data) IN (SELECT Empresa,Produto,Data FROM LivEstMovimentoFlagTmp)"
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************************
    Termometro2.Value = Termometro2.Max
    '************************************************************************************************************************************
    Termometro2.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    LblMens(3) = Mens3
    '****************************************************************************************************************************
    MsgBox "Sucesso !!!", vbInformation, "Atenção !!!"
End Sub
Private Sub TxtCodigo_Click()
    AjustaWorkEmp
End Sub
Private Sub TxtCodigo_GotFocus()
    TxtCodigo.SelStart = 0
    TxtCodigo.SelLength = Len(TxtCodigo)
End Sub
Private Sub TxtCodigo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
    End If
End Sub
Private Sub TxtCodigo_LostFocus()
        MascTip = "##": MascCpo = TxtCodigo: Mascara: TxtCodigo = MascRet
        If Trim(TxtCodigo) = "" Then TxtCodigo = "01"
        SQL = " SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtCodigo)
        Set TblCadEmpresa = AbreTabela.SqlSELECT(SQL)
        If TblCadEmpresa.EOF Then
            MsgBox "Não Cadastrado", vbExclamation, "Atenção !!!"
            AjustaWorkEmp
            Exit Sub
        Else
            LblFantasia.Caption = TblCadEmpresa("Fantasia")
        End If
End Sub
Private Sub TxtData_GotFocus()
    If (TxtData = "" Or Val(TxtData) = 0) Then
        TxtData = Format(MDataUlt(Date), "DD/MM/YYYY")
    End If
    TxtData.SelStart = 0
    TxtData.SelLength = Len(TxtData)
    TxtData.BackColor = &H80000016
End Sub
Private Sub TxtData_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtData_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtData_LostFocus()
    TxtData.BackColor = &H80000005
    If Len(TxtData) <> 0 Then
        Set Foco = Me.TxtData
        MascTip = "##/##/####": MascCpo = TxtData: Mascara: TxtData = MDataUlt(MascRet)
        AjustaWorkEmp
    End If
End Sub
Private Sub AjustaWorkEmp()
    SQL = " SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TxtCodigo)
    Set TblCadEmpresa = AbreTabela.SqlSELECT(SQL)
    If Not (TblCadEmpresa.EOF) Then
        LblFantasia.Caption = TblCadEmpresa("Fantasia")
    End If
    
    SQL = "UPDATE " + "T" + UsuarioCodigo + "_WorkEmp SET "
    SQL = SQL + " Empresa = '" + TxtCodigo + "', "
    SQL = SQL + " Data = " + MSqlDat(TxtData) + ", "
    SQL = SQL + " Fantasia = '" + TblCadEmpresa("Fantasia") + "'"
    AbreTabela.SqlSELECT (SQL)
    
    LblFantasia = TblCadEmpresa("Fantasia")
    Set TblCadEmpresa = Nothing
    LblEmpresa(1) = TxtCodigo + "-" + LblFantasia + " " + TxtData
    LblEmpresa(2) = TxtCodigo + "-" + LblFantasia + " " + TxtData
    LblEmpresa(3) = TxtCodigo + "-" + LblFantasia + " " + TxtData
    
    SQL = " SELECT * FROM " + "T" + UsuarioCodigo + "_WorkEmp"
    Set TblWorkEmp = AbreTabela.SqlSELECT(SQL)
    
    
    SQL = " SELECT * FROM LivAjustaM3Obs"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblWorkEmp("Empresa") <> TblCons("Empresa") Or TblWorkEmp("Data") <> TblCons("Data") Then
       LblMens(1) = ""
       LblMens(2) = ""
       LblMens(3) = ""
    End If
    Set TblCons = Nothing
    
    AjustaM3Obs

End Sub
Private Sub AjustaM3Obs()
    SQL = "UPDATE LivAjustaM3Obs SET " + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TxtCodigo) + "," + Chr(13)
    SQL = SQL + " Data = " + MSqlDat(TxtData) + "," + Chr(13)
    SQL = SQL + " MENS_1 = " + MSqlStr(LblMens(1)) + "," + Chr(13)
    SQL = SQL + " MENS_2 = " + MSqlStr(LblMens(2)) + "," + Chr(13)
    SQL = SQL + " MENS_3 = " + MSqlStr(LblMens(3)) + " " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
End Sub
Private Sub CmdBuscar_Click()
    If LblMens(2) = "" Then Exit Sub
    '******************************************************************************************************
    Screen.MousePointer = vbHourglass
    '******************************************************************************************************
    Dim RegistroInventario  As String
    RegistroInventario = Right(LblMens(2), 8)
    '******************************************************************************************************
    SQL = " SELECT SUM(Total) AS Total" + Chr(13)
    SQL = SQL + " FROM  LivEstInvItem" + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(RegistroInventario) + Chr(13)
    SQL = SQL + " AND   Quantidade > 0" + Chr(13)
    SQL = SQL + " AND   Total > 0" + Chr(13)
    Set TblConsTotal = AbreTabela.SqlSELECT(SQL)
    LblApurado = PFormat(TblConsTotal(0), "999.999.99#,##")
    TxtDesejado = PFormat(TblConsTotal(0), "99999999#,##")
    Set TblConsTotal = Nothing
    '******************************************************************************************************
    Screen.MousePointer = 0
    '******************************************************************************************************
End Sub
Private Sub TxtDesejado_GotFocus()
    TxtDesejado.SelStart = 0
    TxtDesejado.SelLength = Len(TxtDesejado)
    TxtDesejado.BackColor = &H80000016
End Sub
Private Sub TxtDesejado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDesejado_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDesejado_LostFocus()
    TxtDesejado.BackColor = &H80000005
    If Len(TxtDesejado) <> 0 Then
        MascTip = "99999999#,##": MascCpo = TxtDesejado: Mascara: TxtDesejado = MascRet
    End If
End Sub
Private Sub CmdAjustar_Click()
    If LblMens(2) = "" Then Exit Sub
    '******************************************************************************************************
    Screen.MousePointer = vbHourglass
    '******************************************************************************************************
    Dim RegistroInventario  As String
    RegistroInventario = Right(LblMens(2), 8)
    '******************************************************************************************************
    Screen.MousePointer = vbHourglass
    '******************************************************************************************************
    SQL = " UPDATE LivEstInvItem SET" + Chr(13)
    SQL = SQL + " Quantidade = 0," + Chr(13)
    SQL = SQL + " Unitario = 0," + Chr(13)
    SQL = SQL + " Total = 0" + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(RegistroInventario) + Chr(13)
    SQL = SQL + " AND   (Quantidade < 0" + Chr(13)
    SQL = SQL + "        OR  Unitario < 0" + Chr(13)
    SQL = SQL + "        OR  Total < 0" + Chr(13)
    SQL = SQL + "       )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************
    SQL = " UPDATE LivEstInvItem SET" + Chr(13)
    SQL = SQL + " Total = ROUND(Total* (" + PFormat(MVal(TxtDesejado), "99999999999#.##") + " / " + PFormat(MVal(LblApurado), "99999999999#.##") + "),2)" + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(RegistroInventario) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************
    SQL = " UPDATE LivEstInvItem SET" + Chr(13)
    SQL = SQL + " Total = Total + " + PFormat(MVal(TxtDesejado), "99999999999#.##") + Chr(13)
    SQL = SQL + "                                            - (SELECT SUM(Total) FROM LivEstInvItem"
    SQL = SQL + "                                               WHERE Registro = " + MSqlStr(RegistroInventario) + Chr(13)
    SQL = SQL + "                                              )"
    SQL = SQL + " WHERE Registro = " + MSqlStr(RegistroInventario) + Chr(13)
    SQL = SQL + " AND   Produto IN (" + Chr(13)
    SQL = SQL + "                   SELECT Produto FROM  " + Chr(13)
    SQL = SQL + "                                      (" + Chr(13)
    SQL = SQL + "                                       SELECT Produto FROM LivEstInvItem" + Chr(13)
    SQL = SQL + "                                       WHERE Registro = " + MSqlStr(RegistroInventario) + Chr(13)
    SQL = SQL + "                                       ORDER BY Total DESC" + Chr(13)
    SQL = SQL + "                                      )" + Chr(13)
    SQL = SQL + "                   WHERE ROWNUM <= 1" + Chr(13)
    SQL = SQL + "                  )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************
    SQL = " UPDATE LivEstInvItem SET" + Chr(13)
    SQL = SQL + " Unitario = Total / Quantidade" + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(RegistroInventario) + Chr(13)
    SQL = SQL + " AND   Quantidade <> 0"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************
    SQL = " INSERT INTO LivEstInvItem (Registro,Produto,Quantidade,Unitario,Total)" + Chr(13)
    SQL = SQL + " SELECT " + MSqlStr(RegistroInventario) + ",Produto,0,0,0" + Chr(13)
    SQL = SQL + " FROM LivEstMovimento" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TxtCodigo) + Chr(13)
    SQL = SQL + " GROUP BY Produto" + Chr(13)
    SQL = SQL + " MINUS" + Chr(13)
    SQL = SQL + " SELECT Registro,Produto,0,0,0" + Chr(13)
    SQL = SQL + " FROM LivEstInvItem" + Chr(13)
    SQL = SQL + " WHERE Registro = " + MSqlStr(RegistroInventario) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************
    Screen.MousePointer = 0
    '******************************************************************************************************
    MsgBox "Sucesso !!!", vbInformation, "Atenção !!!"
End Sub
Private Sub CmdAjustarGems_Click()
    If LblMens(2) = "" Then Exit Sub
    '******************************************************************************************************
    Screen.MousePointer = vbHourglass
    '******************************************************************************************************
    Dim RegistroInventario  As String
    RegistroInventario = Right(LblMens(2), 8)
    '******************************************************************************************************
    Screen.MousePointer = vbHourglass
    '******************************************************************************************************
    SQL = " UPDATE EstGemsItem I SET" + Chr(13)
    SQL = SQL + " (I.Quantidade,I.Unitario,I.Total) = (SELECT M.Quantidade,M.Unitario,M.Total" + Chr(13)
    SQL = SQL + "                                      FROM   LivEstInvItem M" + Chr(13)
    SQL = SQL + "                                      WHERE M.Registro = " + MSqlStr(RegistroInventario) + Chr(13)
    SQL = SQL + "                                      AND    I.Produto = M.Produto" + Chr(13)
    SQL = SQL + "                                     )" + Chr(13)
    SQL = SQL + " WHERE EXISTS    (SELECT 1 FROM LivEstInvItem  Mx" + Chr(13)
    SQL = SQL + "                  WHERE Mx.Registro = " + MSqlStr(RegistroInventario) + Chr(13)
    SQL = SQL + "                  AND    I.Produto = Mx.Produto" + Chr(13)
    SQL = SQL + "                  )" + Chr(13)
    SQL = SQL + " AND    I.Registro  IN (SELECT Registro FROM EstGems" + Chr(13)
    SQL = SQL + "                        WHERE Empresa = " + MSqlStr(TxtCodigo) + Chr(13)
    SQL = SQL + "                        AND   Data = " + MSqlDat(TxtData) + Chr(13)
    SQL = SQL + "                        AND   TipoGems = '5'" + Chr(13)
    SQL = SQL + "                       )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************
    SQL = " UPDATE LivEstMovimento I SET" + Chr(13)
    SQL = SQL + " (I.Final,I.FinalCM,I.FinalTotal) = (SELECT M.Quantidade,M.Unitario,M.Total" + Chr(13)
    SQL = SQL + "                                     FROM   LivEstInvItem M" + Chr(13)
    SQL = SQL + "                                     WHERE M.Registro = " + MSqlStr(RegistroInventario) + Chr(13)
    SQL = SQL + "                                     AND    I.Produto = M.Produto" + Chr(13)
    SQL = SQL + "                                    )" + Chr(13)
    SQL = SQL + " WHERE EXISTS    (SELECT 1 FROM LivEstInvItem  Mx" + Chr(13)
    SQL = SQL + "                  WHERE  Mx.Registro = " + MSqlStr(RegistroInventario) + Chr(13)
    SQL = SQL + "                  AND    I.Produto = Mx.Produto" + Chr(13)
    SQL = SQL + "                 )" + Chr(13)
    SQL = SQL + " AND    I.Gems  IN (SELECT Registro FROM EstGems" + Chr(13)
    SQL = SQL + "                    WHERE Empresa = " + MSqlStr(TxtCodigo) + Chr(13)
    SQL = SQL + "                    AND   Data = " + MSqlDat(TxtData) + Chr(13)
    SQL = SQL + "                    AND   TipoGems = '5'" + Chr(13)
    SQL = SQL + "                   )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************
    SQL = " DELETE LivEstInvItem" + Chr(13)
    SQL = SQL + " WHERE  (Registro,Produto)" + Chr(13)
    SQL = SQL + " IN (SELECT Registro,Produto" + Chr(13)
    SQL = SQL + "     FROM   (" + Chr(13)
    SQL = SQL + "             SELECT" + Chr(13)
    SQL = SQL + "             L.Registro," + Chr(13)
    SQL = SQL + "             L.Data," + Chr(13)
    SQL = SQL + "             I.Produto," + Chr(13)
    SQL = SQL + "             P.Nome," + Chr(13)
    SQL = SQL + "             I.Quantidade" + Chr(13)
    SQL = SQL + "             FROM   LivEstInv L," + Chr(13)
    SQL = SQL + "                    LivEstInvItem I," + Chr(13)
    SQL = SQL + "                    CadProduto P" + Chr(13)
    SQL = SQL + "             WHERE L.Registro = I.Registro" + Chr(13)
    SQL = SQL + "             AND   I.Produto = P.Codigo" + Chr(13)
    SQL = SQL + "             AND   I.Quantidade = 0" + Chr(13)
    SQL = SQL + "             AND   L.Empresa = " + MSqlStr(TxtCodigo) + Chr(13)
    SQL = SQL + "             AND   L.Data" + MSqlDatBt(MDataPri(TxtData), MDataUlt(TxtData)) + Chr(13)
    SQL = SQL + "            )" + Chr(13)
    SQL = SQL + "    )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************
    Screen.MousePointer = 0
    '******************************************************************************************************
    MsgBox "Sucesso !!!", vbInformation, "Atenção !!!"
End Sub
Private Sub Form_Unload(Cancel As Integer)
   '****************************************************************************************************************************
   If ArquivExiste(PastaLinner + "SEN") = True Then Kill PastaLinner + "SEN"
End Sub







