VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Begin VB.Form FrmLivEstGemsEfetEstoque 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Efetivação das GEMS"
   ClientHeight    =   6300
   ClientLeft      =   45
   ClientTop       =   435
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
   Icon            =   "FrmLivEstGemsEfetEstoque.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6300
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6390
      Left            =   60
      TabIndex        =   0
      Top             =   0
      Width           =   11505
      _Version        =   65536
      _ExtentX        =   20294
      _ExtentY        =   11271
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
      Begin VB.Frame FrameGeral 
         Height          =   6075
         Left            =   60
         TabIndex        =   5
         Top             =   150
         Width           =   11280
         Begin VB.CommandButton CmdOK 
            Caption         =   "&OK"
            Height          =   800
            Left            =   90
            Picture         =   "FrmLivEstGemsEfetEstoque.frx":08CA
            Style           =   1  'Graphical
            TabIndex        =   3
            Top             =   5130
            Width           =   5500
         End
         Begin VB.CommandButton CmdCancel 
            Caption         =   "&Sair"
            Height          =   800
            Left            =   5640
            Picture         =   "FrmLivEstGemsEfetEstoque.frx":1194
            Style           =   1  'Graphical
            TabIndex        =   4
            Top             =   5130
            Width           =   5500
         End
         Begin Threed.SSFrame SSFrame2 
            Height          =   4905
            Left            =   150
            TabIndex        =   1
            Top             =   120
            Width           =   5295
            _Version        =   65536
            _ExtentX        =   9340
            _ExtentY        =   8652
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
            Begin VB.Label LblMsn 
               Alignment       =   2  'Center
               BackColor       =   &H000000FF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "AGUARDE"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   36
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   915
               Left            =   210
               TabIndex        =   7
               Top             =   3870
               Visible         =   0   'False
               Width           =   4755
            End
            Begin VB.Label LblPeriodo 
               Alignment       =   2  'Center
               AutoSize        =   -1  'True
               Caption         =   "Período a Efetivar : 01/01/2009 a 31/01/2009"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   -1  'True
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00800000&
               Height          =   240
               Left            =   630
               TabIndex        =   6
               Top             =   3420
               Width           =   4005
            End
            Begin VB.Image Image2 
               BorderStyle     =   1  'Fixed Single
               Height          =   1995
               Left            =   1600
               Picture         =   "FrmLivEstGemsEfetEstoque.frx":149E
               Stretch         =   -1  'True
               Top             =   1290
               Width           =   1995
            End
            Begin VB.Line Line1 
               BorderColor     =   &H80000005&
               X1              =   30
               X2              =   5280
               Y1              =   1140
               Y2              =   1140
            End
            Begin VB.Label LblTit 
               Alignment       =   2  'Center
               Caption         =   "Esta rotina efetiva as movimentações das GEMS para a formação dos Estoques Fiscais."
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00800000&
               Height          =   585
               Left            =   120
               TabIndex        =   2
               Top             =   330
               Width           =   5085
            End
         End
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   3000
            Left            =   7000
            Picture         =   "FrmLivEstGemsEfetEstoque.frx":23A9
            Stretch         =   -1  'True
            Top             =   1000
            Width           =   3000
         End
      End
   End
End
Attribute VB_Name = "FrmLivEstGemsEfetEstoque"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim PerIni As String
Dim PerFim As String
Dim Cancelar As Boolean

Private Sub Form_Load()
     On Error Resume Next
     FrmLivEstMovimento.Hide
     On Error GoTo 0
     '****************************************************************************************************************************
     ServerOk = "OK"
     Me.Height = 6885
     Me.Width = 11595
     Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
     '****************************************************************************************************************************
     TimerOk = False
     Me.Show
     DoEvents
     '****************************************************************************************************************************
     If Not (Transfer = UCase("LivEstLote_EfetivaGemsInventario") Or Transfer = UCase("LivEstLote_EfetivaGems")) Then
             Transfer = "": Me.Hide
             SelDataIni = ""
             SelDataFin = ""
             FrmSelDataPeriodo.Show 1
             If Transfer = "" Then
                Cancelar = True
                Unload Me
                Exit Sub
            End If
            '****************************************************************************************************************************
            LblPeriodo = "Período a Efetivar : " + Left(Transfer, 10) + " a " + Right(Transfer, 10)
            '****************************************************************************************************************************
            PerIni = Left(Transfer, 10)
            PerFim = Right(Transfer, 10)
            '****************************************************************************************************************************
            DoEvents
    Else
            '****************************************************************************************************************************
            LblPeriodo = "Período a Efetivar : " + Format(MDataPri(TblWorkEmp("Data")), "DD/MM/YYYY") + " a " + Format(MDataUlt(TblWorkEmp("Data")), "DD/MM/YYYY")
            '****************************************************************************************************************************
            PerIni = Format(MDataPri(TblWorkEmp("Data")), "DD/MM/YYYY")
            PerFim = Format(MDataUlt(TblWorkEmp("Data")), "DD/MM/YYYY")
            '****************************************************************************************************************************
            DoEvents
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM LivEstMovimentoTipo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) <> 11 Then
         '************************************************************************************************************************
         SQL = "DELETE  LivEstMovimentoTipo"
         AbreTabela.SqlSELECT (SQL)
         '************************************************************************************************************************
         Dim FaseTipo(11) As String
         '************************************************************************************************************************
         FaseTipo(1) = UCase("01 COMPRAS")
         FaseTipo(2) = UCase("02 ENTR.BONIF")
         FaseTipo(3) = UCase("03 TR.ENTRADA")
         FaseTipo(4) = UCase("04 ENTR.DVS")
         FaseTipo(5) = UCase("05 TR.SAIDA")
         FaseTipo(6) = UCase("06 SAIDA.DVS")
         FaseTipo(7) = UCase("07 DEVOLUÇÃO")
         FaseTipo(8) = UCase("08 SAIDA.FAT")
         FaseTipo(9) = UCase("09 SAIDA.DIR")
         FaseTipo(10) = UCase("10 SAIDA.VEN")
         FaseTipo(11) = UCase("11 INVENTARIO")
         For A = 1 To 11
             SQL = "INSERT INTO LivEstMovimentoTipo (Codigo,Tipo) "
             SQL = SQL + " VALUES ("
             SQL = SQL + AspTip + MFormat(A, "##") + AspTip + ","
             SQL = SQL + AspTip + Mid(FaseTipo(A), 4) + AspTip + ")"
             AbreTabela.SqlSELECT (SQL)
         Next A
     End If
     Set TblCons = Nothing
     Screen.MousePointer = 0
     '****************************************************************************************************************************
    If (Transfer = UCase("LivEstLote_EfetivaGemsInventario") Or Transfer = UCase("LivEstLote_EfetivaGems")) Then
        CmdOk_Click
    End If
End Sub
Private Sub CmdOk_Click()
    Dim GemsInventario As Boolean
    '****************************************************************************************************************************
    GemsInventario = False
    If Transfer = UCase("LivEstLote_EfetivaGemsInventario") Then
        Me.Hide
        Msg = MsgBox("Deseja Efetivar Somente a Gems de Inventário ???", vbQuestion + vbYesNo + vbDefaultButton1, "Atenção !!!")
        If Msg = vbYes Then
           GemsInventario = True
        End If
        Me.Show
        DoEvents
    End If
    '****************************************************************************************************************************
    '********************************************* EFETIVAR GEMS ****************************************************************
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    LblMsn.Visible = True
    '****************************************************************************************************************************
    '************************************* EXECUÇÃO DA PB INTEGRACAOESTGEM ******************************************************
    '****************************************************************************************************************************
    Arquivo.Close
    Main
    '****************************************************************************************************************************
    SQL_PB = "IntegracaoEstGem"
    Dim IntegracaoTerceirosNumber As Integer
    Dim GemsInventarioNumber As Integer
    If IntegracaoTerceiros = True Then
        IntegracaoTerceirosNumber = 1
    Else
        IntegracaoTerceirosNumber = 0
    End If
    If GemsInventario = True Then
        GemsInventarioNumber = 1
    Else
        GemsInventarioNumber = 0
    End If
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
        .Parameters(0).Value = PerIni
        .Parameters(1).Value = PerFim
        .Parameters(2).Value = ""
        .Parameters(3).Value = GemsInventarioNumber
        .Parameters(4).Value = IntegracaoTerceirosNumber
        .Parameters(5).Value = MNull(TblWorkEmp("Empresa"))
        .CommandType = adCmdStoredProc
        .Execute
    End With

    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Unload Me
End Sub
'*********************************************************************************************************************************
Private Sub CmdCancel_Click()
     Unload Me
End Sub
'*********************************************************************************************************************************
Private Sub Form_Unload(Cancel As Integer)
   ServerOk = ""
   On Error Resume Next
   If Cancelar = True Then Exit Sub
   FrmLivEstEfetivar.Show
End Sub


