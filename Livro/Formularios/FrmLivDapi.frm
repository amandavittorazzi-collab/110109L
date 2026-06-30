VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivDapi 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "DAPI"
   ClientHeight    =   6405
   ClientLeft      =   2895
   ClientTop       =   3240
   ClientWidth     =   11505
   Icon            =   "FrmLivDapi.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11475
      _Version        =   65536
      _ExtentX        =   20241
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
      Begin VB.CommandButton CmdBusCam 
         Caption         =   "..."
         Height          =   255
         Left            =   8640
         TabIndex        =   28
         Top             =   5780
         Width           =   385
      End
      Begin VB.Frame Frame2 
         Height          =   5000
         Left            =   120
         TabIndex        =   9
         Top             =   210
         Width           =   3855
         Begin VB.Frame Frame5 
            Height          =   3435
            Left            =   90
            TabIndex        =   10
            Top             =   1440
            Width           =   3675
            Begin VB.TextBox TxtEnergia 
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   2220
               TabIndex        =   25
               Top             =   2070
               Width           =   855
            End
            Begin VB.TextBox TxtCofins 
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   2220
               TabIndex        =   23
               Top             =   1680
               Width           =   855
            End
            Begin VB.TextBox TxtFolha 
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   2220
               TabIndex        =   22
               Top             =   1335
               Width           =   855
            End
            Begin VB.TextBox TxtEmpregados 
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   2220
               TabIndex        =   20
               Top             =   1005
               Width           =   855
            End
            Begin VB.TextBox TxtDataLimite 
               Enabled         =   0   'False
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   2220
               TabIndex        =   18
               Text            =   "00/00/0000"
               Top             =   675
               Width           =   855
            End
            Begin VB.CheckBox ChkDapiSub 
               Caption         =   "DAPI para substituição?"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Left            =   50
               TabIndex        =   12
               Top             =   180
               Width           =   3000
            End
            Begin VB.CheckBox ChkRegime 
               Caption         =   "Regime especial de fiscalização"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   210
               Left            =   50
               TabIndex        =   11
               Top             =   450
               Width           =   3000
            End
            Begin VB.Label Label8 
               Caption         =   "Data limite para pagamento:"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   60
               TabIndex        =   27
               Top             =   720
               Width           =   1860
            End
            Begin VB.Label Label7 
               Caption         =   "Energia Elétrica consumida no período (em Kwh):"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   375
               Left            =   75
               TabIndex        =   26
               Top             =   2040
               Width           =   2025
            End
            Begin VB.Label Label5 
               Caption         =   "Valor Cofins:"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   75
               TabIndex        =   24
               Top             =   1710
               Width           =   1785
            End
            Begin VB.Label Label3 
               Caption         =   "Valor folha de pagamento:"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   75
               TabIndex        =   21
               Top             =   1365
               Width           =   1785
            End
            Begin VB.Label Label2 
               Caption         =   "Nº empregados ultimo periodo:"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   255
               Left            =   60
               TabIndex        =   19
               Top             =   1035
               Width           =   1995
            End
         End
         Begin VB.Image Image1 
            Height          =   1110
            Left            =   75
            Picture         =   "FrmLivDapi.frx":030A
            Top             =   120
            Width           =   3210
         End
      End
      Begin VB.Frame Frame3 
         Height          =   5000
         Left            =   4080
         TabIndex        =   2
         Top             =   200
         Width           =   7035
         Begin VB.ListBox ListaEmpresa 
            BackColor       =   &H80000018&
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2580
            Left            =   495
            Sorted          =   -1  'True
            TabIndex        =   6
            Top             =   465
            Width           =   6000
         End
         Begin VB.ListBox ListaEmpresaSelecionado 
            BackColor       =   &H80000018&
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   900
            Left            =   495
            Sorted          =   -1  'True
            TabIndex        =   5
            Top             =   3825
            Width           =   6000
         End
         Begin VB.CommandButton CmdNenhumEmpresa 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   3480
            Picture         =   "FrmLivDapi.frx":166B
            Style           =   1  'Graphical
            TabIndex        =   4
            Top             =   3075
            Visible         =   0   'False
            Width           =   350
         End
         Begin VB.CommandButton CmdTodosEmpresa 
            BackColor       =   &H8000000D&
            Height          =   350
            Left            =   3120
            Picture         =   "FrmLivDapi.frx":1835
            Style           =   1  'Graphical
            TabIndex        =   3
            Top             =   3075
            Visible         =   0   'False
            Width           =   350
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   495
            TabIndex        =   8
            Top             =   210
            Width           =   6000
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   495
            TabIndex        =   7
            Top             =   3570
            Width           =   6000
         End
      End
      Begin VB.TextBox TxtCaminho 
         Height          =   285
         Left            =   4020
         TabIndex        =   1
         Top             =   5790
         Width           =   4515
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   11010
         Top             =   330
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
      Begin Threed.SSCommand CmdImpCancel 
         Height          =   600
         Left            =   9150
         TabIndex        =   13
         ToolTipText     =   "Sair"
         Top             =   5650
         Width           =   1995
         _Version        =   65536
         _ExtentX        =   3528
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivDapi.frx":19FF
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   600
         Left            =   870
         TabIndex        =   14
         ToolTipText     =   "Gerar Arquivo "
         Top             =   5655
         Width           =   500
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivDapi.frx":1D19
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   285
         Left            =   390
         Top             =   5250
         Visible         =   0   'False
         Width           =   10740
         _ExtentX        =   18944
         _ExtentY        =   503
         ForeColor       =   -2147483639
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   192
         Picture         =   "FrmLivDapi.frx":2033
         FillStyle       =   1
         CaptionStyle    =   1
      End
      Begin Threed.SSCommand CmdFiltrar 
         Height          =   600
         Left            =   420
         TabIndex        =   15
         ToolTipText     =   "Filtrar Dados"
         Top             =   5655
         Visible         =   0   'False
         Width           =   500
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivDapi.frx":204F
      End
      Begin Threed.SSCommand CmdValidar 
         Height          =   600
         Left            =   1680
         TabIndex        =   16
         ToolTipText     =   "Validar"
         Top             =   5640
         Visible         =   0   'False
         Width           =   495
         _Version        =   65536
         _ExtentX        =   882
         _ExtentY        =   1058
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivDapi.frx":25E9
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Caminho do Arquivo :"
         Height          =   195
         Left            =   2430
         TabIndex        =   17
         Top             =   5820
         Width           =   1515
      End
   End
End
Attribute VB_Name = "FrmLivDapi"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim EmpresaSel                                                                  As String
Dim TblConsReg                                                                  As Recordset
Dim TblConsLoop                                                                 As Recordset
Dim TblConsDiferencas                                                           As Recordset
Dim DiaUltRef, DiaPriRef, AnoMesRef, SQLReg, SQLLoop, SQLDif, MesAnoDapi, StrFormat As String
Dim NumFormat, Difsoma                                                          As Double
Dim Linha                                                                       As Integer
Dim CreditoAjuste, DebitoAjuste, SaldoAnterior, Credito, DebitoEstorno, IcmsTotal As Double
Dim SaldoCredor, Debito, CreditoEstorno, SaldoDevedor, Deducoes                 As Double
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6780
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    '***************************************************************************************************************************
    SQL = " SELECT * FROM   CadEmpresa WHERE Codigo<>'00' ORDER BY Codigo" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + Left(TblCons("Fantasia") + Space(20), 20) + TblCons("Nome"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
End Sub
Private Sub ChkRegime_Click()
    If ChkRegime.Value = 1 Then
        TxtDataLimite.Enabled = True
        TxtDataLimite.SetFocus
        TxtDataLimite.SelStart = 0
        TxtDataLimite.SelLength = 10
    Else
        TxtDataLimite.Text = "00/00/0000"
        TxtDataLimite.Enabled = False
    End If
End Sub
Private Sub GeraEntradas()
'''CREATE OR REPLACE VIEW VI_DAPI_ENTRADAS (
'''  LINHA,
'''  VALORCONTABIL,
'''  BASECALCULOICMS,
'''  IMPOSTOICMS,
'''  SEM_APROVEITAMENTO,
'''  ISENTASICMS,
'''  OUTRASICMS,
'''  BC_REDUZIDA,
'''  DIFERIDAS,
'''  SUSPENSAS,
'''  ICMSST,
'''  OUTRAS,
'''  EMPRESA,
'''  MesAno
''') AS
'''SELECT '016' LINHA,
'''         COALESCE(ROUND(SUM(VALORCONTABIL),2),0) VALORCONTABIL,
'''         COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''         COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''         0 SEM_APROVEITAMENTO,
'''         COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''--Processo: 158140 Alterado por: Junior em 19/04/2012
'''/*         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRASICMS,*/ --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 AS OUTRASICMS,                                                  --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 BC_REDUZIDA,
'''         0 DIFERIDAS,
'''         0 SUSPENSAS,
'''         COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*         0 OUTRAS,*/                                                     --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRAS,         --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         EMPRESA,
'''         TO_CHAR(DATAENTRADA,'MMYYYY') MESANO
'''    From LIVENTRADAAPU
'''   WHERE CFOP IN ('1101','1102','1111','1113','1116','1117','1118','1120','1121','1122',
'''                  '1124','1125','1126','1401','1403','1501','1651','1652')
'''   GROUP BY EMPRESA,
'''            TO_CHAR(DATAENTRADA,'MMYYYY')
'''  Union All
'''  -- TRANSFERENCIAS - DENTRO DO ESTADO
'''  SELECT '017' LINHA,
'''         COALESCE(ROUND(SUM(VALORCONTABIL),2),0) VALORCONTABIL,
'''         COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''         COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''         0 SEM_APROVEITAMENTO,
'''         COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''--Processo: 158140 Alterado por: Junior em 19/04/2012
'''/*         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRASICMS,*/ --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 AS OUTRASICMS,                                                  --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 BC_REDUZIDA,
'''         0 DIFERIDAS,
'''         0 SUSPENSAS,
'''         COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*         0 OUTRAS,*/                                                     --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRAS,         --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         EMPRESA,
'''         TO_CHAR(DATAENTRADA,'MMYYYY') MESANO
'''    From LIVENTRADAAPU
'''   WHERE CFOP IN ('1151','1152','1153','1154','1408','1409','1658','1659')
'''   GROUP BY EMPRESA,
'''            TO_CHAR(DATAENTRADA,'MMYYYY')
'''  Union All
'''  -- DEVOLUCAO - DENTRO DO ESTADO
'''  SELECT '018' LINHA,
'''         COALESCE(ROUND(SUM(VALORCONTABIL),2),0) VALORCONTABIL,
'''         COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''         COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''         0 SEM_APROVEITAMENTO,
'''         COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''--Processo: 158140 Alterado por: Junior em 19/04/2012
'''/*         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRASICMS,*/ --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 AS OUTRASICMS,                                                  --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 BC_REDUZIDA,
'''         0 DIFERIDAS,
'''         0 SUSPENSAS,
'''         COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*         0 OUTRAS,*/                                                     --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRAS,         --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         EMPRESA,
'''         TO_CHAR(DATAENTRADA,'MMYYYY') MESANO
'''    From LIVENTRADAAPU
'''   WHERE CFOP IN ('1201','1202','1203','1204','1205','1206','1207','1208','1209','1410',
'''                  '1411','1503','1504','1660','1661','1662')
'''   GROUP BY EMPRESA,
'''            TO_CHAR(DATAENTRADA,'MMYYYY')
'''  Union All
'''  -- ENERGIA ELETRICA - DENTRO DO ESTADO
'''  SELECT '019' LINHA,
'''         COALESCE(ROUND(SUM(VALORCONTABIL),2),0) VALORCONTABIL,
'''         COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''         COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''         0 SEM_APROVEITAMENTO,
'''         COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''--Processo: 158140 Alterado por: Junior em 19/04/2012
'''/*         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRASICMS,*/ --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 AS OUTRASICMS,                                                  --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 BC_REDUZIDA,
'''         0 DIFERIDAS,
'''         0 SUSPENSAS,
'''         COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*         0 OUTRAS,*/                                                     --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRAS,         --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         EMPRESA,
'''         TO_CHAR(DATAENTRADA,'MMYYYY') MESANO
'''    From LIVENTRADAAPU
'''   WHERE CFOP IN ('1251','1252','1253','1254','1255','1256','1257')
'''   GROUP BY EMPRESA,
'''            TO_CHAR(DATAENTRADA,'MMYYYY')
'''  Union All
'''  -- COMUNICACAO - DENTRO DO ESTADO
'''  SELECT '020' LINHA,
'''         COALESCE(ROUND(SUM(VALORCONTABIL),2),0) VALORCONTABIL,
'''         COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''         COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''         0 SEM_APROVEITAMENTO,
'''         COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''--Processo: 158140 Alterado por: Junior em 19/04/2012
'''/*         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRASICMS,*/ --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 AS OUTRASICMS,                                                  --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 BC_REDUZIDA,
'''         0 DIFERIDAS,
'''         0 SUSPENSAS,
'''         COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*         0 OUTRAS,*/                                                     --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRAS,         --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         EMPRESA,
'''         TO_CHAR(DATAENTRADA,'MMYYYY') MESANO
'''    From LIVENTRADAAPU
'''   WHERE CFOP IN ('1301','1302','1303','1304','1305','1306')
'''   GROUP BY EMPRESA,
'''            TO_CHAR(DATAENTRADA,'MMYYYY')
'''  Union All
'''  -- TRANSPORTE - DENTRO DO ESTADO
'''  SELECT '021' LINHA,
'''         COALESCE(ROUND(SUM(VALORCONTABIL),2),0) VALORCONTABIL,
'''         COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''         COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''         0 SEM_APROVEITAMENTO,
'''         COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''--Processo: 158140 Alterado por: Junior em 19/04/2012
'''/*         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRASICMS,*/ --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 AS OUTRASICMS,                                                  --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 BC_REDUZIDA,
'''         0 DIFERIDAS,
'''         0 SUSPENSAS,
'''         COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*         0 OUTRAS,*/                                                     --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRAS,         --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         EMPRESA,
'''         TO_CHAR(DATAENTRADA,'MMYYYY') MESANO
'''    From LIVENTRADAAPU
'''   WHERE CFOP IN ('1351','1352','1353','1354','1355','1356','1360','1931','1932')
'''   GROUP BY EMPRESA,
'''            TO_CHAR(DATAENTRADA,'MMYYYY')
'''  Union All
'''  -- ATIVO PERMANENTE - DENTRO DO ESTADO
'''  SELECT '022' LINHA,
'''         COALESCE(ROUND(SUM(VALORCONTABIL),2),0) VALORCONTABIL,
'''         COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''         COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''         0 SEM_APROVEITAMENTO,
'''         COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''--Processo: 158140 Alterado por: Junior em 19/04/2012
'''/*         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRASICMS,*/ --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 AS OUTRASICMS,                                                  --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 BC_REDUZIDA,
'''         0 DIFERIDAS,
'''         0 SUSPENSAS,
'''         COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*         0 OUTRAS,*/                                                     --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRAS,         --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         EMPRESA,
'''         TO_CHAR(DATAENTRADA,'MMYYYY') MESANO
'''    From LIVENTRADAAPU
'''   WHERE CFOP IN ('1406','1551','1552','1553','1554','1555','1604')
'''   GROUP BY EMPRESA,
'''            TO_CHAR(DATAENTRADA,'MMYYYY')
'''  Union All
'''  -- USO E CONSUMO - DENTRO DO ESTADO
'''  SELECT '023' LINHA,
'''         COALESCE(ROUND(SUM(VALORCONTABIL),2),0) VALORCONTABIL,
'''         COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''         COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''         0 SEM_APROVEITAMENTO,
'''         COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''--Processo: 158140 Alterado por: Junior em 19/04/2012
'''/*         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRASICMS,*/ --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 AS OUTRASICMS,                                                  --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 BC_REDUZIDA,
'''         0 DIFERIDAS,
'''         0 SUSPENSAS,
'''         COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*         0 OUTRAS,*/                                                     --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRAS,         --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         EMPRESA,
'''         TO_CHAR(DATAENTRADA,'MMYYYY') MESANO
'''    From LIVENTRADAAPU
'''   WHERE CFOP IN ('1407','1556','1557','1653')
'''   GROUP BY EMPRESA,
'''            TO_CHAR(DATAENTRADA,'MMYYYY')
'''  Union All
'''  -- OUTRAS - DENTRO DO ESTADO
'''  SELECT '024' LINHA,
'''         COALESCE(ROUND(SUM(VALORCONTABIL),2),0) VALORCONTABIL,
'''         COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''         COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''         0 SEM_APROVEITAMENTO,
'''         COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''--Processo: 158140 Alterado por: Junior em 19/04/2012
'''/*         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRASICMS,*/ --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 AS OUTRASICMS,                                                  --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 BC_REDUZIDA,
'''         0 DIFERIDAS,
'''         0 SUSPENSAS,
'''         COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*         0 OUTRAS,*/                                                     --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRAS,         --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         EMPRESA,
'''         TO_CHAR(DATAENTRADA,'MMYYYY') MESANO
'''    From LIVENTRADAAPU
'''   WHERE CFOP IN ('1414','1415','1451','1452','1901','1902','1903','1904','1905','1906',
'''                  '1907','1908','1909','1910','1911','1912','1913','1914','1915','1916',
'''                  '1917','1918','1919','1920','1921','1922','1923','1924','1925','1926',
'''                  '1949','1663','1664','1933','1505','1506')
'''   GROUP BY EMPRESA,
'''            TO_CHAR(DATAENTRADA,'MMYYYY')
'''  Union All
'''  -- COMPRAS - FORA DO ESTADO
'''  SELECT '026' LINHA,
'''         COALESCE(ROUND(SUM(VALORCONTABIL),2),0) VALORCONTABIL,
'''         COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''         COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''         0 SEM_APROVEITAMENTO,
'''         COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''--Processo: 158140 Alterado por: Junior em 19/04/2012
'''/*         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRASICMS,*/ --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 AS OUTRASICMS,                                                  --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 BC_REDUZIDA,
'''         0 DIFERIDAS,
'''         0 SUSPENSAS,
'''         COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*         0 OUTRAS,*/                                                     --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRAS,         --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         EMPRESA,
'''         TO_CHAR(DATAENTRADA,'MMYYYY') MESANO
'''    From LIVENTRADAAPU
'''   WHERE CFOP IN ('2101','2102','2111','2113','2116','2117','2118','2120','2121','2122',
'''                  '2124','2125','2126','2401','2403','2501','2651','2652')
'''   GROUP BY EMPRESA,
'''            TO_CHAR(DATAENTRADA,'MMYYYY')
'''  Union All
'''  -- TRANSFERENCIAS - FORA DO ESTADO
'''  SELECT '027' LINHA,
'''         COALESCE(ROUND(SUM(VALORCONTABIL),2),0) VALORCONTABIL,
'''         COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''         COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''         0 SEM_APROVEITAMENTO,
'''         COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''--Processo: 158140 Alterado por: Junior em 19/04/2012
'''/*         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRASICMS,*/ --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 AS OUTRASICMS,                                                  --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 BC_REDUZIDA,
'''         0 DIFERIDAS,
'''         0 SUSPENSAS,
'''         COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*         0 OUTRAS,*/                                                     --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRAS,         --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         EMPRESA,
'''         TO_CHAR(DATAENTRADA,'MMYYYY') MESANO
'''    From LIVENTRADAAPU
'''   WHERE CFOP IN ('2151','2152','2153','2154','2408','2409','2658','2659')
'''   GROUP BY EMPRESA,
'''            TO_CHAR(DATAENTRADA,'MMYYYY')
'''  Union All
'''  -- DEVOLUCAO - FORA DO ESTADO
'''  SELECT '028' LINHA,
'''         COALESCE(ROUND(SUM(VALORCONTABIL),2),0) VALORCONTABIL,
'''         COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''         COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''         0 SEM_APROVEITAMENTO,
'''         COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''--Processo: 158140 Alterado por: Junior em 19/04/2012
'''/*         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRASICMS,*/ --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 AS OUTRASICMS,                                                  --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 BC_REDUZIDA,
'''         0 DIFERIDAS,
'''         0 SUSPENSAS,
'''         COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*         0 OUTRAS,*/                                                     --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRAS,         --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         EMPRESA,
'''         TO_CHAR(DATAENTRADA,'MMYYYY') MESANO
'''    From LIVENTRADAAPU
'''   WHERE CFOP IN ('2201','2202','2203','2204','2205','2206','2207','2208','2209','2410',
'''                  '2411','2503','2504','2660','2661','2662')
'''   GROUP BY EMPRESA,
'''            TO_CHAR(DATAENTRADA,'MMYYYY')
'''  Union All
'''  -- ENERGIA ELETRICA - FORA DO ESTADO
'''  SELECT '029' LINHA,
'''         COALESCE(ROUND(SUM(VALORCONTABIL),2),0) VALORCONTABIL,
'''         COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''         COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''         0 SEM_APROVEITAMENTO,
'''         COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''--Processo: 158140 Alterado por: Junior em 19/04/2012
'''/*         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRASICMS,*/ --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 AS OUTRASICMS,                                                  --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 BC_REDUZIDA,
'''         0 DIFERIDAS,
'''         0 SUSPENSAS,
'''         COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*         0 OUTRAS,*/                                                     --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRAS,         --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         EMPRESA,
'''         TO_CHAR(DATAENTRADA,'MMYYYY') MESANO
'''    From LIVENTRADAAPU
'''   WHERE CFOP IN ('2251','2252','2253','2254','2255','2256','2257')
'''   GROUP BY EMPRESA,
'''            TO_CHAR(DATAENTRADA,'MMYYYY')
'''  Union All
'''  -- COMUNICACAO - FORA DO ESTADO
'''  SELECT '030' LINHA,
'''         COALESCE(ROUND(SUM(VALORCONTABIL),2),0) VALORCONTABIL,
'''         COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''         COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''         0 SEM_APROVEITAMENTO,
'''         COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''--Processo: 158140 Alterado por: Junior em 19/04/2012
'''/*         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRASICMS,*/ --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 AS OUTRASICMS,                                                  --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 BC_REDUZIDA,
'''         0 DIFERIDAS,
'''         0 SUSPENSAS,
'''         COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*         0 OUTRAS,*/                                                     --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRAS,         --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         EMPRESA,
'''         TO_CHAR(DATAENTRADA,'MMYYYY') MESANO
'''    From LIVENTRADAAPU
'''   WHERE CFOP IN ('2301','2302','2303','2304','2305','2306')
'''   GROUP BY EMPRESA,
'''            TO_CHAR(DATAENTRADA,'MMYYYY')
'''  Union All
'''  -- TRANSPORTE - FORA DO ESTADO
'''  SELECT '031' LINHA,
'''         COALESCE(ROUND(SUM(VALORCONTABIL),2),0) VALORCONTABIL,
'''         COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''         COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''         0 SEM_APROVEITAMENTO,
'''         COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''--Processo: 158140 Alterado por: Junior em 19/04/2012
'''/*         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRASICMS,*/ --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 AS OUTRASICMS,                                                  --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 BC_REDUZIDA,
'''         0 DIFERIDAS,
'''         0 SUSPENSAS,
'''         COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*         0 OUTRAS,*/                                                     --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRAS,         --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         EMPRESA,
'''         TO_CHAR(DATAENTRADA,'MMYYYY') MESANO
'''    From LIVENTRADAAPU
'''   WHERE CFOP IN ('2351','2352','2353','2354','2355','2356','2931','2932')
'''   GROUP BY EMPRESA,
'''            TO_CHAR(DATAENTRADA,'MMYYYY')
'''  Union All
'''  -- ATIVO PERMANENTE - FORA DO ESTADO
'''  SELECT '032' LINHA,
'''         COALESCE(ROUND(SUM(VALORCONTABIL),2),0) VALORCONTABIL,
'''         COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''         COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''         0 SEM_APROVEITAMENTO,
'''         COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''--Processo: 158140 Alterado por: Junior em 19/04/2012
'''/*         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRASICMS,*/ --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 AS OUTRASICMS,                                                  --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 BC_REDUZIDA,
'''         0 DIFERIDAS,
'''         0 SUSPENSAS,
'''         COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*         0 OUTRAS,*/                                                     --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRAS,         --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         EMPRESA,
'''         TO_CHAR(DATAENTRADA,'MMYYYY') MESANO
'''    From LIVENTRADAAPU
'''   WHERE CFOP IN ('2406','2551','2552','2553','2554','2555')
'''   GROUP BY EMPRESA,
'''            TO_CHAR(DATAENTRADA,'MMYYYY')
'''  Union All
'''  -- USO E CONSUMO - FORA DO ESTADO
'''  SELECT '033' LINHA,
'''         COALESCE(ROUND(SUM(VALORCONTABIL),2),0) VALORCONTABIL,
'''         COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''         COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''         0 SEM_APROVEITAMENTO,
'''         COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''--Processo: 158140 Alterado por: Junior em 19/04/2012
'''/*         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRASICMS,*/ --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 AS OUTRASICMS,                                                  --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 BC_REDUZIDA,
'''         0 DIFERIDAS,
'''         0 SUSPENSAS,
'''         COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*         0 OUTRAS,*/                                                     --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRAS,         --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         EMPRESA,
'''         TO_CHAR(DATAENTRADA,'MMYYYY') MESANO
'''    From LIVENTRADAAPU
'''   WHERE CFOP IN ('2407','2556','2557','2653')
'''   GROUP BY EMPRESA,
'''            TO_CHAR(DATAENTRADA,'MMYYYY')
'''  Union All
'''  -- OUTRAS - FORA DO ESTADO
'''  SELECT '034' LINHA,
'''         COALESCE(ROUND(SUM(VALORCONTABIL),2),0) VALORCONTABIL,
'''         COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''         COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''         0 SEM_APROVEITAMENTO,
'''         COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''--Processo: 158140 Alterado por: Junior em 19/04/2012
'''/*         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRASICMS,*/ --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 AS OUTRASICMS,                                                  --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 BC_REDUZIDA,
'''         0 DIFERIDAS,
'''         0 SUSPENSAS,
'''         COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*         0 OUTRAS,*/                                                     --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRAS,         --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         EMPRESA,
'''         TO_CHAR(DATAENTRADA,'MMYYYY') MESANO
'''    From LIVENTRADAAPU
'''   WHERE CFOP IN ('2414','2415','2901','2902','2903','2904','2905','2906','2907','2908',
'''                  '2909','2910','2911','2912','2913','2914','2915','2916','2917','2918',
'''                  '2919','2920','2921','2922','2923','2924','2925','2949','2663','2664',
'''                  '2933','2505','2506')
'''   GROUP BY EMPRESA,
'''            TO_CHAR(DATAENTRADA,'MMYYYY')
'''  Union All
'''  -- COMPRAS - EXTERIOR
'''  SELECT '036' LINHA,
'''         COALESCE(ROUND(SUM(VALORCONTABIL),2),0) VALORCONTABIL,
'''         COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''         COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''         0 SEM_APROVEITAMENTO,
'''         COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''--Processo: 158140 Alterado por: Junior em 19/04/2012
'''/*         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRASICMS,*/ --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 AS OUTRASICMS,                                                  --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 BC_REDUZIDA,
'''         0 DIFERIDAS,
'''         0 SUSPENSAS,
'''         COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*         0 OUTRAS,*/                                                     --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRAS,         --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         EMPRESA,
'''         TO_CHAR(DATAENTRADA,'MMYYYY') MESANO
'''    From LIVENTRADAAPU
'''   WHERE CFOP IN ('3101','3102','3126','3127','3651','3652','3653')
'''   GROUP BY EMPRESA,
'''            TO_CHAR(DATAENTRADA,'MMYYYY')
'''  Union All
'''  -- DEVOLUCAO - EXTERIOR
'''  SELECT '037' LINHA,
'''         COALESCE(ROUND(SUM(VALORCONTABIL),2),0) VALORCONTABIL,
'''         COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''         COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''         0 SEM_APROVEITAMENTO,
'''         COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''--Processo: 158140 Alterado por: Junior em 19/04/2012
'''/*         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRASICMS,*/ --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 AS OUTRASICMS,                                                  --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 BC_REDUZIDA,
'''         0 DIFERIDAS,
'''         0 SUSPENSAS,
'''         COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*         0 OUTRAS,*/                                                     --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRAS,         --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         EMPRESA,
'''         TO_CHAR(DATAENTRADA,'MMYYYY') MESANO
'''    From LIVENTRADAAPU
'''   WHERE CFOP IN ('3201','3202','3205','3206','3207','3211','3503')
'''   GROUP BY EMPRESA,
'''            TO_CHAR(DATAENTRADA,'MMYYYY')
'''  Union All
'''  -- COMUNICAÇÃO/TRANSPORTE/ENERGIA ELETRICA - EXTERIOR                    --Processo: 158140 Alterado por: Junior em 24/04/2012
'''  SELECT '038' LINHA,
'''         COALESCE(ROUND(SUM(VALORCONTABIL),2),0) VALORCONTABIL,
'''         COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''         COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''         0 SEM_APROVEITAMENTO,
'''         COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''--Processo: 158140 Alterado por: Junior em 19/04/2012
'''/*         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRASICMS,*/ --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 AS OUTRASICMS,                                                  --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 BC_REDUZIDA,
'''         0 DIFERIDAS,
'''         0 SUSPENSAS,
'''         COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*         0 OUTRAS,*/                                                     --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRAS,         --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         EMPRESA,
'''         TO_CHAR(DATAENTRADA,'MMYYYY') MESANO
'''    From LIVENTRADAAPU
'''   WHERE CFOP IN ('3251','3301','3351','3352','3353','3354','3355','3356')
'''   GROUP BY EMPRESA,
'''            TO_CHAR(DATAENTRADA,'MMYYYY')
'''  Union All
'''  -- ATIVO PERMANENTE - EXTERIOR
'''  SELECT '039' LINHA,
'''         COALESCE(ROUND(SUM(VALORCONTABIL),2),0) VALORCONTABIL,
'''         COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''         COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''         0 SEM_APROVEITAMENTO,
'''         COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''--Processo: 158140 Alterado por: Junior em 19/04/2012
'''/*         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRASICMS,*/ --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 AS OUTRASICMS,                                                  --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 BC_REDUZIDA,
'''         0 DIFERIDAS,
'''         0 SUSPENSAS,
'''         COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*         0 OUTRAS,*/                                                     --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRAS,         --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         EMPRESA,
'''         TO_CHAR(DATAENTRADA,'MMYYYY') MESANO
'''    From LIVENTRADAAPU
'''   WHERE CFOP IN ('3551','3553')
'''   GROUP BY EMPRESA,
'''            TO_CHAR(DATAENTRADA,'MMYYYY')
'''  Union All
'''  -- USO E CONSUMO - EXTERIOR
'''  SELECT '040' LINHA,
'''         COALESCE(ROUND(SUM(VALORCONTABIL),2),0) VALORCONTABIL,
'''         COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''         COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''         0 SEM_APROVEITAMENTO,
'''         COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''--Processo: 158140 Alterado por: Junior em 19/04/2012
'''/*         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRASICMS,*/ --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 AS OUTRASICMS,                                                  --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 BC_REDUZIDA,
'''         0 DIFERIDAS,
'''         0 SUSPENSAS,
'''         COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*         0 OUTRAS,*/                                                     --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRAS,         --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         EMPRESA,
'''         TO_CHAR(DATAENTRADA,'MMYYYY') MESANO
'''    From LIVENTRADAAPU
'''   WHERE CFOP IN ('3556','3653')
'''   GROUP BY EMPRESA,
'''            TO_CHAR(DATAENTRADA,'MMYYYY')
'''  Union All
'''  -- OUTRAS - EXTERIOR
'''  SELECT '041' LINHA,
'''         COALESCE(ROUND(SUM(VALORCONTABIL),2),0) VALORCONTABIL,
'''         COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''         COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''         0 SEM_APROVEITAMENTO,
'''         COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''--Processo: 158140 Alterado por: Junior em 19/04/2012
'''/*         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRASICMS,*/ --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 AS OUTRASICMS,                                                  --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         0 BC_REDUZIDA,
'''         0 DIFERIDAS,
'''         0 SUSPENSAS,
'''         COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*         0 OUTRAS,*/                                                     --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRAS,         --Processo: 158140 Alterado por: Junior em 19/04/2012
'''         EMPRESA,
'''         TO_CHAR(DATAENTRADA,'MMYYYY') MESANO
'''    From LIVENTRADAAPU
'''   WHERE CFOP IN ('3930','3949')
'''   GROUP BY EMPRESA,
'''            TO_CHAR(DATAENTRADA,'MMYYYY')
'''/
'''
'''GRANT DEBUG,DELETE,FLASHBACK,INSERT,MERGE VIEW,ON COMMIT REFRESH,QUERY REWRITE,REFERENCES,SELECT,UPDATE ON VI_DAPI_ENTRADAS TO ERNANE;
'''GRANT DEBUG,DELETE,FLASHBACK,INSERT,MERGE VIEW,ON COMMIT REFRESH,QUERY REWRITE,REFERENCES,SELECT,UPDATE ON VI_DAPI_ENTRADAS TO JULIO;
'''GRANT SELECT ON VI_DAPI_ENTRADAS TO ROL_LINNER;
End Sub
Private Sub GeraSaidas()
'''CREATE OR REPLACE VIEW VI_DAPI_SAIDAS (
'''  LINHA,
'''  VALORCONTABIL,
'''  BASECALCULOICMS,
'''  IMPOSTOICMS,
'''  ISENTASICMS,
'''  OUTRASICMS,
'''  BC_REDUZIDA,
'''  DIFERIDAS,
'''  SUSPENSAS,
'''  ICMSST,
'''  OUTRAS,
'''  EMPRESA,
'''  MesAno
''') AS
'''SELECT '044' LINHA,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2)  + ROUND(SUM(ISENTASICMS),2) + ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) VALORCONTABIL,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''       COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''       COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''/*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''/*     COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) OUTRASICMS,*/ /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       0 OUTRASICMS,                                                            /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       0 BC_REDUZIDA,
'''       0 DIFERIDAS,
'''       0 SUSPENSAS,
'''       COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*       0 OUTRAS,*/                                                            /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) OUTRAS,       /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       EMPRESA,
'''       TO_CHAR(DATAEMISSAO,'MMYYYY') MESANO
'''  From LIVSAIDAAPU
'''   WHERE CFOP IN ('5101','5102','5103','5104','5105','5106','5109','5110','5111','5112',
'''                  '5113','5114','5115','5116','5117','5118','5119','5120','5122','5123',
'''                  '5124','5125','5401','5402','5403','5405','5501','5502','5651','5652',
'''                  '5653','5654','5655','5656','5933')
''' GROUP BY EMPRESA,
'''          TO_CHAR(DATAEMISSAO,'MMYYYY')
'''Union All
'''/* TRANSFERENCIAS - DENTRO DO ESTADO*/
'''SELECT '045' LINHA,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2)  + ROUND(SUM(ISENTASICMS),2) + ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) VALORCONTABIL,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''       COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''       COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''/*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''/*     COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) OUTRASICMS,*/ /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       0 OUTRASICMS,                                                            /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       0 BC_REDUZIDA,
'''       0 DIFERIDAS,
'''       0 SUSPENSAS,
'''       COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*       0 OUTRAS,*/                                                            /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) OUTRAS,       /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       EMPRESA,
'''       TO_CHAR(DATAEMISSAO,'MMYYYY') MESANO
'''  From LIVSAIDAAPU
''' WHERE CFOP IN ('5151','5152','5153','5155','5156','5408','5409','5552','5557','5658',
'''                '5659')
''' GROUP BY EMPRESA,
'''          TO_CHAR(DATAEMISSAO,'MMYYYY')
'''Union All
'''/* DEVOLUCAO - DENTRO DO ESTADO*/
'''SELECT '046' LINHA,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2)  + ROUND(SUM(ISENTASICMS),2) + ROUND(SUM(OUTRASICMS + IMPOSTOIPI + ICMSST),2),0) VALORCONTABIL,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''       COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''       COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''/*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''/*     COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI + ICMSST),2),0) OUTRASICMS,*/ /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       0 OUTRASICMS,                                                            /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       0 BC_REDUZIDA,
'''       0 DIFERIDAS,
'''       0 SUSPENSAS,
'''       0 ICMSST, /* COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,*/
'''/*       0 OUTRAS,*/                                                            /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI + ICMSST),2),0) OUTRAS,       /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       EMPRESA,
'''       TO_CHAR(DATAEMISSAO,'MMYYYY') MESANO
'''  From LIVSAIDAAPU
''' WHERE CFOP IN ('5201','5202','5205','5206','5207','5208','5209','5210','5410','5411',
'''                '5412','5413','5503','5553','5556','5660','5661','5662')
''' GROUP BY EMPRESA,
'''          TO_CHAR(DATAEMISSAO,'MMYYYY')
'''Union All
'''/* ENERGIA ELETRICA - DENTRO DO ESTADO*/
'''SELECT '047' LINHA,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2)  + ROUND(SUM(ISENTASICMS),2) + ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) VALORCONTABIL,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''       COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''       COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''/*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''/*     COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) OUTRASICMS,*/ /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       0 OUTRASICMS,                                                            /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       0 BC_REDUZIDA,
'''       0 DIFERIDAS,
'''       0 SUSPENSAS,
'''       0 ICMSST, /* COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,*/
'''/*       0 OUTRAS,*/                                                            /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) OUTRAS,       /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       EMPRESA,
'''       TO_CHAR(DATAEMISSAO,'MMYYYY') MESANO
'''  From LIVSAIDAAPU
''' WHERE CFOP IN ('5251','5252','5253','5254','5255','5256','5257','5258')
''' GROUP BY EMPRESA,
'''          TO_CHAR(DATAEMISSAO,'MMYYYY')
'''Union All
'''/* COMUNICAÃ¿Ã¿O - DENTRO DO ESTADO*/
'''SELECT '048' LINHA,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2)  + ROUND(SUM(ISENTASICMS),2) + ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) VALORCONTABIL,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''       COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''       COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''/*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''/*     COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) OUTRASICMS,*/ /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       0 OUTRASICMS,                                                            /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       0 BC_REDUZIDA,
'''       0 DIFERIDAS,
'''       0 SUSPENSAS,
'''       COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*       0 OUTRAS,*/                                                            /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) OUTRAS,       /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       EMPRESA,
'''       TO_CHAR(DATAEMISSAO,'MMYYYY') MESANO
'''  From LIVSAIDAAPU
''' WHERE CFOP IN ('5301','5302','5303','5304','5305','5306','5307')
''' GROUP BY EMPRESA,
'''          TO_CHAR(DATAEMISSAO,'MMYYYY')
'''Union All
'''/* TRANSPORTE - DENTRO DO ESTADO*/
'''SELECT '049' LINHA,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2)  + ROUND(SUM(ISENTASICMS),2) + ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) VALORCONTABIL,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''       COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''       COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''/*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''/*     COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) OUTRASICMS,*/ /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       0 OUTRASICMS,                                                            /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       0 BC_REDUZIDA,
'''       0 DIFERIDAS,
'''       0 SUSPENSAS,
'''       COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*       0 OUTRAS,*/                                                            /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) OUTRAS,       /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       EMPRESA,
'''       TO_CHAR(DATAEMISSAO,'MMYYYY') MESANO
'''  From LIVSAIDAAPU
''' WHERE CFOP IN ('5351','5352','5353','5354','5355','5356','5357','5359','5360')
''' GROUP BY EMPRESA,
'''          TO_CHAR(DATAEMISSAO,'MMYYYY')
'''Union All
'''/* OUTRAS - DENTRO DO ESTADO*/
'''SELECT '050' LINHA,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2)  + ROUND(SUM(ISENTASICMS),2) + ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2)  + ROUND(SUM(ICMSST),2),0) VALORCONTABIL,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''       COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''       COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''/*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''/*     COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRASICMS,*/          /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       0 OUTRASICMS,                                                            /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       0 BC_REDUZIDA,
'''       0 DIFERIDAS,
'''       0 SUSPENSAS,
'''       COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*       0 OUTRAS,*/                                                            /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRAS,                /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       EMPRESA,
'''       TO_CHAR(DATAEMISSAO,'MMYYYY') MESANO
'''  From LIVSAIDAAPU
''' WHERE CFOP IN ('5414','5415','5451','5551','5554','5555','5901','5902','5903','5904',
'''                '5905','5906','5907','5908','5909','5910','5911','5912','5913','5914',
'''                '5915','5916','5917','5918','5919','5920','5921','5922','5923','5924',
'''                '5925','5926','5927','5928','5929','5931','5932','5949','5657','5663',
'''                '5664','5665','5666','5933','5504','5505')
''' GROUP BY EMPRESA,
'''          TO_CHAR(DATAEMISSAO,'MMYYYY')
'''Union All
'''/* VENDAS - FORA DO ESTADO*/
'''SELECT '052' LINHA,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2)  + ROUND(SUM(ISENTASICMS),2) + ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) VALORCONTABIL,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''       COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''       COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''/*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''/*     COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) OUTRASICMS,*/ /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       0 OUTRASICMS,                                                            /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       0 BC_REDUZIDA,
'''       0 DIFERIDAS,
'''       0 SUSPENSAS,
'''       COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*       0 OUTRAS,*/                                                            /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       Case WHEN
'''         COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) < 0 THEN    /*Processo: 209089 Alterado por: Sergio e Leonardo em 11/01/2016*/
'''0          Else
'''       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0)
'''       END OUTRAS,       /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       EMPRESA,
'''       TO_CHAR(DATAEMISSAO,'MMYYYY') MESANO
'''  From LIVSAIDAAPU
''' WHERE CFOP IN ('6101','6102','6103','6104','6105','6106','6107','6108','6109','6110',
'''                '6111','6112','6113','6114','6115','6116','6117','6118','6119','6120',
'''                '6122','6123','6124','6125','6401','6402','6403','6404','6501','6502',
'''                '6651','6652','6653','6654','6655','6656')
''' GROUP BY EMPRESA,
'''          TO_CHAR(DATAEMISSAO,'MMYYYY')
'''Union All
'''/* TRANSFERENCIAS - FORA DO ESTADO*/
'''SELECT '053' LINHA,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2)  + ROUND(SUM(ISENTASICMS),2) + ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) VALORCONTABIL,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''       COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''       COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''/*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''/*     COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) OUTRASICMS,*/ /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       0 OUTRASICMS,                                                            /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       0 BC_REDUZIDA,
'''       0 DIFERIDAS,
'''       0 SUSPENSAS,
'''       COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*       0 OUTRAS,*/                                                            /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) OUTRAS,       /*Processo: 158140 Alterado por: Junior em 23/04/2012*/
'''       EMPRESA,
'''       TO_CHAR(DATAEMISSAO,'MMYYYY') MESANO
'''  From LIVSAIDAAPU
''' WHERE CFOP IN ('6151','6152','6153','6155','6156','6408','6409','6552','6557','6658',
'''                '6659')
''' GROUP BY EMPRESA,
'''          TO_CHAR(DATAEMISSAO,'MMYYYY')
'''Union All
'''/* DEVOLUCAO - FORA DO ESTADO*/
'''SELECT '054' LINHA,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2)  + ROUND(SUM(ISENTASICMS),2) + ROUND(SUM(OUTRASICMS + IMPOSTOIPI + ICMSST),2),0) VALORCONTABIL,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''       COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''       COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''/*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''/*       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI + ICMSST),2),0) OUTRASICMS,*//*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       0 OUTRASICMS,                                                             /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       0 BC_REDUZIDA,
'''       0 DIFERIDAS,
'''       0 SUSPENSAS,
'''       0 ICMSST, /*COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST, VALOR DEVE IR COMO OUTRAS por "Flavia"*/
'''/*       0 OUTRAS,*/                                                            /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI + ICMSST),2),0) OUTRAS,       /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       EMPRESA,
'''       TO_CHAR(DATAEMISSAO,'MMYYYY') MESANO
'''  From LIVSAIDAAPU
''' WHERE CFOP IN ('6201','6202','6205','6206','6207','6208','6209','6210','6410',
'''                '6411','6412','6413','6503','6553','6556','6660','6661','6662')
''' GROUP BY EMPRESA,
'''          TO_CHAR(DATAEMISSAO,'MMYYYY')
'''Union All
'''/* ENERGIA ELETRICA - FORA DO ESTADO*/
'''SELECT '055' LINHA,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2)  + ROUND(SUM(ISENTASICMS),2) + ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) VALORCONTABIL,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''       COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''       COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''/*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''/*       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) OUTRASICMS,*//*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       0 OUTRASICMS,                                                             /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       0 BC_REDUZIDA,
'''       0 DIFERIDAS,
'''       0 SUSPENSAS,
'''       COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*       0 OUTRAS,*/                                                            /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) OUTRAS,       /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       EMPRESA,
'''       TO_CHAR(DATAEMISSAO,'MMYYYY') MESANO
'''  From LIVSAIDAAPU
''' WHERE CFOP IN ('6251','6252','6253','6254','6255','6256','6257','6258')
''' GROUP BY EMPRESA,
'''          TO_CHAR(DATAEMISSAO,'MMYYYY')
'''Union All
'''/* COMUNICAÃ¿Ã¿O - FORA DO ESTADO*/
'''SELECT '056' LINHA,
'''      COALESCE(ROUND(SUM(BASECALCULOICMS),2)  + ROUND(SUM(ISENTASICMS),2) + ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) VALORCONTABIL,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''       COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''       COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''/*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''/*       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) OUTRASICMS,*/ /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       0 ICMSOUTRAS,                                                              /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       0 BC_REDUZIDA,
'''       0 DIFERIDAS,
'''       0 SUSPENSAS,
'''       COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*       0 OUTRAS,*/                                                              /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) OUTRAS,         /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       EMPRESA,
'''       TO_CHAR(DATAEMISSAO,'MMYYYY') MESANO
'''  From LIVSAIDAAPU
''' WHERE CFOP IN ('6301','6302','6303','6304','6305','6306','6307')
''' GROUP BY EMPRESA,
'''          TO_CHAR(DATAEMISSAO,'MMYYYY')
'''Union All
'''/* TRANSPORTE - FORA DO ESTADO*/
'''SELECT '057' LINHA,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2)  + ROUND(SUM(ISENTASICMS),2) + ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) VALORCONTABIL,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''       COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''       COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''/*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''/*       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) OUTRASICMS,*/ /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       0 OUTRASICMS,                                                              /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       0 BC_REDUZIDA,
'''       0 DIFERIDAS,
'''       0 SUSPENSAS,
'''       COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*       0 OUTRAS,*/                                                              /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) OUTRAS,         /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       EMPRESA,
'''       TO_CHAR(DATAEMISSAO,'MMYYYY') MESANO
'''  From LIVSAIDAAPU
''' WHERE CFOP IN ('6351','6352','6353','6354','6355','6356','6357','6359','6360')
''' GROUP BY EMPRESA,
'''          TO_CHAR(DATAEMISSAO,'MMYYYY')
'''Union All
'''/* OUTRAS - FORA DO ESTADO*/
'''SELECT '058' LINHA,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2) + ROUND(SUM(ISENTASICMS),2) + ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) + ROUND(SUM(ICMSST),2) VALORCONTABIL,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''       COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''       COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''/*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''/*       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRASICMS,*/          /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       0 OUTRASICMS,                                                              /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       0 BC_REDUZIDA,
'''       0 DIFERIDAS,
'''       0 SUSPENSAS,
'''       COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*       0 OUTRAS,*/                                                              /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI),2),0) OUTRAS,
'''       EMPRESA,
'''       TO_CHAR(DATAEMISSAO,'MMYYYY') MESANO
'''  From LIVSAIDAAPU
''' WHERE CFOP IN ('6414','6415','6551','6554','6555','6901','6902','6903','6904','6905',
'''                '6906','6907','6908','6909','6910','6911','6912','6913','6914','6915',
'''                '6916','6917','6918','6919','6920','6921','6922','6923','6924','6925',
'''                '6929','6931','6932','6949','6657','6663','6664','6665','6666','6933',
'''                '6504','6505')
''' GROUP BY EMPRESA,
'''          TO_CHAR(DATAEMISSAO,'MMYYYY')
'''Union All
'''/* VENDAS - EXTERIOR*/
'''SELECT '060' LINHA,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2)  + ROUND(SUM(ISENTASICMS),2) + ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) VALORCONTABIL,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''       COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''       COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''/*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''/*       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) OUTRASICMS,*/ /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       0 OUTRASICMS,                                                              /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       0 BC_REDUZIDA,
'''       0 DIFERIDAS,
'''       0 SUSPENSAS,
'''       COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*       0 OUTRAS,*/                                                              /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) OUTRAS,         /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       EMPRESA,
'''       TO_CHAR(DATAEMISSAO,'MMYYYY') MESANO
'''  From LIVSAIDAAPU
''' WHERE CFOP IN ('7101','7102','7105','7106','7127','7651','7654')
''' GROUP BY EMPRESA,
'''          TO_CHAR(DATAEMISSAO,'MMYYYY')
'''Union All
'''/* DEVOLUCAO - EXTERIOR*/
'''SELECT '061' LINHA,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2)  + ROUND(SUM(ISENTASICMS),2) + ROUND(SUM(OUTRASICMS + IMPOSTOIPI + ICMSST),2),0) VALORCONTABIL,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''       COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''       COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''/*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''/*       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI + ICMSST),2),0) OUTRASICMS,*/ /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       0 OUTRASICMS,                                                              /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       0 BC_REDUZIDA,
'''       0 DIFERIDAS,
'''       0 SUSPENSAS,
'''       0 ICMSST, /* COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,*/
'''/*       0 OUTRAS,*/                                                              /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI + ICMSST),2),0) OUTRAS,         /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       EMPRESA,
'''       TO_CHAR(DATAEMISSAO,'MMYYYY') MESANO
'''  From LIVSAIDAAPU
''' WHERE CFOP IN ('7201','7202','7205','7206','7207','7210','7211','7553','7556')
''' GROUP BY EMPRESA,
'''          TO_CHAR(DATAEMISSAO,'MMYYYY')
'''Union All
'''/* COMUNICACAO/TRANSPORTE/ENERGIA ELETRICA - EXTERIOR*/
'''SELECT '062' LINHA,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2)  + ROUND(SUM(ISENTASICMS),2) + ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) VALORCONTABIL,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''       COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''       COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''/*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''/*       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) OUTRASICMS,*/ /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       0 OUTRASICMS,                                                              /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       0 BC_REDUZIDA,
'''       0 DIFERIDAS,
'''       0 SUSPENSAS,
'''       COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*       0 OUTRAS,*/                                                              /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) OUTRAS,         /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       EMPRESA,
'''       TO_CHAR(DATAEMISSAO,'MMYYYY') MESANO
'''  From LIVSAIDAAPU
''' WHERE CFOP IN ('7251','7301','7358')
''' GROUP BY EMPRESA,
'''          TO_CHAR(DATAEMISSAO,'MMYYYY')
'''Union All
'''/* OUTRAS - EXTERIOR*/
'''SELECT '063' LINHA,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2)  + ROUND(SUM(ISENTASICMS),2) + ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) VALORCONTABIL,
'''       COALESCE(ROUND(SUM(BASECALCULOICMS),2),0) BASECALCULOICMS,
'''       COALESCE(ROUND(SUM(IMPOSTOICMS),2),0) IMPOSTOICMS,
'''       COALESCE(ROUND(SUM(ISENTASICMS),2),0) ISENTASICMS,
'''/*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''/*       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) OUTRASICMS,*/ /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       0 OUTRASICMS,                                                              /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       0 BC_REDUZIDA,
'''       0 DIFERIDAS,
'''       0 SUSPENSAS,
'''       COALESCE(ROUND(SUM(ICMSST),2),0) ICMSST,
'''/*       0 OUTRAS,*/                                                              /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       COALESCE(ROUND(SUM(OUTRASICMS + IMPOSTOIPI - ICMSST),2),0) OUTRAS,         /*Processo: 158140 Alterado por: Junior em 24/04/2012*/
'''       EMPRESA,
'''       TO_CHAR(DATAEMISSAO,'MMYYYY') MESANO
'''  From LIVSAIDAAPU
''' WHERE CFOP IN ('7501','7551','7930','7949')
''' GROUP BY EMPRESA,
'''          TO_CHAR(DATAEMISSAO,'MMYYYY')
'''/
'''
'''GRANT DEBUG,DELETE,FLASHBACK,INSERT,MERGE VIEW,ON COMMIT REFRESH,QUERY REWRITE,REFERENCES,SELECT,UPDATE ON VI_DAPI_SAIDAS TO ERNANE;
'''GRANT DEBUG,DELETE,FLASHBACK,INSERT,MERGE VIEW,ON COMMIT REFRESH,QUERY REWRITE,REFERENCES,SELECT,UPDATE ON VI_DAPI_SAIDAS TO JULIO;
'''GRANT SELECT ON VI_DAPI_SAIDAS TO ROL_LINNER;

End Sub
Private Sub CmdImpOk_Click()
    Dim Linha                                                                       As Integer
    Linha = 0
    '***************************************************************************************************************************
    '********************************************* VALIDAÇÃO *******************************************************************
    '***************************************************************************************************************************
    If ListaEmpresaSelecionado.ListCount = 0 Then
        MsgBox "Escolha pelo menos uma empresa."
        Exit Sub
    End If
    '***************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '***************************************************************************************************************************
    MesAnoDapi = Replace(TblWorkEmp("Data"), "/", "")
    MesAnoDapi = Mid(MesAnoDapi, 3, 6)
    SQL = " " + Chr(13)
    SQL = SQL + " SELECT SUM (Total) FROM   (" + Chr(13)
    SQL = SQL + " SELECT COUNT (*) AS Total FROM   VI_DAPI_SAIDAS WHERE Empresa = " + MSqlStr(EmpresaSel) + " AND   Mesano = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQL = SQL + " UNION" + Chr(13)
    SQL = SQL + " SELECT COUNT (*) AS Total FROM   Vi_Dapi_Entradas WHERE Empresa = " + MSqlStr(EmpresaSel) + " AND   Mesano = " + MSqlStr(MesAnoDapi) + ")" + Chr(13)
    Set TblConsReg = AbreTabela.SqlSELECT(SQL)
    If TblConsReg(0) = 0 Then
        MsgBox "Antes de realizar essa operação é necessário fazer a apuração de ICMS."
        Exit Sub
    End If
    Set TblConsReg = Nothing
    If TxtEmpregados.Text = "" Then
        TxtEmpregados.Text = "0"
    End If
    If TxtFolha.Text = "" Then
        TxtFolha.Text = "0"
    End If
    If TxtCofins.Text = "" Then
        TxtCofins.Text = "0"
    End If
    If TxtEnergia.Text = "" Then
        TxtEnergia.Text = "0"
    End If
    '***************************************************************************************************************************
    '********************************************* INICIO DO REGISTRO **********************************************************
    '***************************************************************************************************************************
    SQL = " " + Chr(13)
    SQL = " SELECT * FROM   CadEmpresa WHERE Codigo = " + MSqlStr(EmpresaSel) + Chr(13)
    Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
    '***************************************************************************************************************************
    SQL = " SELECT RegTrib,Cnae FROM   LivCadEmpresa WHERE Codigo = " + MSqlStr(EmpresaSel) + Chr(13)
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    '***************************************************************************************************************************
    For Axa = 1 To Len(TblConsEmpresa("Ie"))
        If Mid$(TblConsEmpresa("Ie"), Axa, 1) >= "0" And Mid$(TblConsEmpresa("Ie"), Axa, 1) <= "9" Then
            Cpo = Cpo + Mid$(TblConsEmpresa("Ie"), Axa, 1)
        End If
    Next Axa
    InscEstadual = Right$("000000000000" + Cpo, 12)
    '***************************************************************************************************************************
    For Axa = 1 To Len(TblConsEmpresa("Cnpj"))
        If Mid$(TblConsEmpresa("Cnpj"), Axa, 1) >= "0" And Mid$(TblConsEmpresa("Cnpj"), Axa, 1) <= "9" Then
            Cpo = Cpo + Mid$(TblConsEmpresa("Cnpj"), Axa, 1)
        End If
    Next Axa
    Cnpj = Right$("00000000000000" + Cpo, 14)
    '***************************************************************************************************************************
    SQL = " SELECT SUM (Total) FROM   (" + Chr(13)
    SQL = SQL + " SELECT COUNT (*) Total" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " UNION All" + Chr(13)
    SQL = SQL + " SELECT COUNT (*) Total" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu)" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '***************************************************************************************************************************
    Arq = TxtCaminho.Text
    '***************************************************************************************************************************
    Open Arq For Output As #1
    numc = Len(InscEstadual)
    If numc < 13 Then
        InscEstadual = "0" + InscEstadual
    End If
    '***************************************************************************************************************************
    '********************************************* REGISTRO 00 *****************************************************************
    '***************************************************************************************************************************
    Print #1, "00";
    Print #1, InscEstadual;
    AnoMesRef = Format(TblWorkEmp("Data"), "YYYYMM")
    Print #1, AnoMesRef;
    DiaUltRef = Mid(MDataUlt(TblWorkEmp("Data")), 1, 2)
    Print #1, DiaUltRef;
    DiaPriRef = Mid(MDataPri(TblWorkEmp("Data")), 1, 2)
    Print #1, DiaPriRef;
    Print #1, "D1";
    If ChkDapiSub.Value = 1 Then
        Print #1, "S";
    Else
        Print #1, "N";
    End If
    Print #1, "000000000";
    Print #1, TblConsLivEmpresa("RegTrib");
    If ChkRegime.Value = 1 Then
        Print #1, "S";
    Else
        Print #1, "N";
    End If
    Print #1, Replace(TxtDataLimite.Text, "/", "");
    Print #1, "N";
    If TblCons(0) > 0 Then
        Print #1, "S";
    Else
        Print #1, "N";
    End If
    Print #1, "N";
    Print #1, TblConsLivEmpresa("CNAE") + "00";
    Print #1, "N"
    Linha = 1
    '***************************************************************************************************************************
    '********************************************* REGISTRO 10 ENTRADAS ********************************************************
    '***************************************************************************************************************************
    SQL = " SELECT SUM (Imposto) FROM   (" + Chr(13)
    SQL = SQL + "  SELECT SUM (-ImpostoIcms) AS Imposto " + Chr(13)
    SQL = SQL + "  FROM   Vi_Dapi_Entradas" + Chr(13)
    SQL = SQL + "  WHERE Empresa = " + MSqlStr(EmpresaSel) + Chr(13)
    SQL = SQL + "  AND   MesAno = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQL = SQL + "  AND   Linha IN ('016','017','018','019','020','021','022','023','024'," + Chr(13)
    SQL = SQL + "                  '026','027','028','029','030','031','032','033','034'," + Chr(13)
    SQL = SQL + "                  '036','037','038','039','040','041'" + Chr(13)
    SQL = SQL + "                  )" + Chr(13)
    SQL = SQL + "  UNION All " + Chr(13)
    SQL = SQL + "  SELECT Credito Imposto FROM   LivResumoApuracao " + Chr(13)
    SQL = SQL + "  WHERE EmpMesAno = " + MSqlStr(EmpresaSel + "-" + Mid(MesAnoDapi, 1, 2) + Mid(MesAnoDapi, 5, 2)) + Chr(13)
    SQL = SQL + " )" + Chr(13)
    Set TblConsDiferencas = AbreTabela.SqlSELECT(SQL)
    Difsoma = TblConsDiferencas(0)
    '***************************************************************************************************************************
    '********************************************* LINHAS 16 A 24 **************************************************************
    '***************************************************************************************************************************
    SQL = " SELECT * FROM   Vi_Dapi_Entradas" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaSel) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQL = SQL + " AND   Linha IN ('016','017','018','019','020','021','022','023','024')" + Chr(13)
    Set TblConsLoop = AbreTabela.SqlSELECT(SQL)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            Linha = 1
            For Linha = 1 To 11 Step 1
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Linha < 10 Then
                    Print #1, "0" + Trim(CStr(Linha));
                Else
                    Print #1, Trim(CStr(Linha));
                End If
                If (TblConsLoop("Linha") = "016") And (Linha = 3) Then
                    NumFormat = Round(TblConsLoop(Linha) + Difsoma, 2) * 100
                Else
                    NumFormat = Round(TblConsLoop(Linha), 2) * 100
                End If
                StrFormat = MFormat(NumFormat, "###############")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Linha
            TblConsLoop.MoveNext
        Wend
    End If
    Set TblConsLoop = Nothing
    '***************************************************************************************************************************
    '********************************************* LINHA 25 ********************************************************************
    '***************************************************************************************************************************
    SQL = " " + Chr(13)
    SQL = SQL + " SELECT " + MSqlStr("025") + " Linha," + Chr(13)
    SQL = SQL + " NVL (SUM (ValorContabil) ,0) ValorContabil," + Chr(13)
    SQL = SQL + " NVL (SUM (BaseCalculoIcms) ,0) BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL (SUM (ImpostoIcms) ,0) ImpostoIcms," + Chr(13)
    SQL = SQL + " 0 Sem_Aproveitamento," + Chr(13)
    SQL = SQL + " NVL (SUM (IsentaSIcms) ,0) IsentaSIcms," + Chr(13)
    SQL = SQL + " 0 OutrasIcms," + Chr(13)                                                                                                            'Isentas/N.Tributadas
    SQL = SQL + " 0 Bc_Reduzida," + Chr(13)
    SQL = SQL + " 0 DIFEridas," + Chr(13)
    SQL = SQL + " 0 Suspensas," + Chr(13)
    SQL = SQL + " NVL (SUM (IcmsSt) ,0) IcmsSt," + Chr(13)
    SQL = SQL + " NVL (SUM (Outras) ,0) Outras" + Chr(13)
    SQL = SQL + " FROM   Vi_Dapi_Entradas" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaSel) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQL = SQL + " AND   Linha IN ('016','017','018','019','020','021','022','023','024')" + Chr(13)
    Set TblConsLoop = AbreTabela.SqlSELECT(SQL)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            Linha = 1
            For Linha = 1 To 11 Step 1
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Linha < 10 Then
                    Print #1, "0" + Trim(CStr(Linha));
                Else
                    Print #1, Trim(CStr(Linha));
                End If
               'Coluna 3-Imposto Creditado
                If Linha = 3 Then
                    NumFormat = Round(TblConsLoop(Linha) + Difsoma, 2) * 100
                Else
                    NumFormat = Round(TblConsLoop(Linha), 2) * 100
                End If
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Linha
            TblConsLoop.MoveNext
        Wend
    End If
    Set TblConsLoop = Nothing
    '***************************************************************************************************************************
    '********************************************* LINHAS 26 A 34 **************************************************************
    '***************************************************************************************************************************
    SQL = " " + Chr(13)
    SQL = SQL + " SELECT * FROM   Vi_Dapi_Entradas" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaSel) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQL = SQL + " AND   Linha IN ('026','027','028','029','030','031','032','033','034')" + Chr(13)
    Set TblConsLoop = AbreTabela.SqlSELECT(SQL)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            Linha = 1
            For Linha = 1 To 11 Step 1
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Linha < 10 Then
                    Print #1, "0" + Trim(CStr(Linha));
                Else
                    Print #1, Trim(CStr(Linha));
                End If
                NumFormat = Round(TblConsLoop(Linha), 2) * 100
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Linha
            TblConsLoop.MoveNext
        Wend
    End If
    Set TblConsLoop = Nothing
    '***************************************************************************************************************************
    '********************************************* LINHA 35 ********************************************************************
    '***************************************************************************************************************************
    SQL = " " + Chr(13)
    SQL = SQL + " SELECT " + MSqlStr("035") + " Linha," + Chr(13)
    SQL = SQL + " NVL (SUM (ValorContabil) ,0) ValorContabil," + Chr(13)
    SQL = SQL + " NVL (SUM (BaseCalculoIcms) ,0) BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL (SUM (ImpostoIcms) ,0) ImpostoIcms," + Chr(13)
    SQL = SQL + " 0 Sem_Aproveitamento," + Chr(13)
    SQL = SQL + " NVL (SUM (IsentaSIcms) ,0) IsentaSIcms," + Chr(13)
    SQL = SQL + " 0 OutrasIcms," + Chr(13)                                                                                                            'Isentas/N.Tributadas
    SQL = SQL + " 0 Bc_Reduzida," + Chr(13)
    SQL = SQL + " 0 DIFEridas," + Chr(13)
    SQL = SQL + " 0 Suspensas," + Chr(13)
    SQL = SQL + " NVL (SUM (IcmsSt) ,0) IcmsSt," + Chr(13)
    SQL = SQL + " NVL (SUM (Outras) ,0) Outras" + Chr(13)
    SQL = SQL + " FROM   Vi_Dapi_Entradas" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaSel) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQL = SQL + " AND   Linha IN ('026','027','028','029','030','031','032','033','034')" + Chr(13)
    Set TblConsLoop = AbreTabela.SqlSELECT(SQL)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            Linha = 1
            For Linha = 1 To 11 Step 1
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Linha < 10 Then
                    Print #1, "0" + Trim(CStr(Linha));
                Else
                    Print #1, Trim(CStr(Linha));
                End If
                NumFormat = Round(TblConsLoop(Linha), 2) * 100
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Linha
            TblConsLoop.MoveNext
        Wend
    End If
    Set TblConsLoop = Nothing
    '***************************************************************************************************************************
    '********************************************* LINHAS 36 A 41 **************************************************************
    '***************************************************************************************************************************
    SQL = " " + Chr(13)
    SQL = SQL + " SELECT * FROM   Vi_Dapi_Entradas" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaSel) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQL = SQL + " AND   Linha IN ('036','037','038','039','040','041')" + Chr(13)
    Set TblConsLoop = AbreTabela.SqlSELECT(SQL)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            Linha = 1
            For Linha = 1 To 11 Step 1
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Linha < 10 Then
                    Print #1, "0" + Trim(CStr(Linha));
                Else
                    Print #1, Trim(CStr(Linha));
                End If
                NumFormat = Round(TblConsLoop(Linha), 2) * 100
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Linha
            TblConsLoop.MoveNext
        Wend
    End If
    Set TblConsLoop = Nothing
    '***************************************************************************************************************************
    '********************************************* LINHA 42 ********************************************************************
    '***************************************************************************************************************************
    SQL = " " + Chr(13)
    SQL = SQL + " SELECT " + MSqlStr("042") + " Linha," + Chr(13)
    SQL = SQL + " NVL (SUM (ValorContabil) ,0) ValorContabil," + Chr(13)
    SQL = SQL + " NVL (SUM (BaseCalculoIcms) ,0) BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL (SUM (ImpostoIcms) ,0) ImpostoIcms," + Chr(13)
    SQL = SQL + " 0 Sem_Aproveitamento," + Chr(13)
    SQL = SQL + " NVL (SUM (IsentaSIcms) ,0) IsentaSIcms," + Chr(13)
    SQL = SQL + " 0 OutrasIcms," + Chr(13)                                                                                                            'Isentas/N.Tributadas
    SQL = SQL + " 0 Bc_Reduzida," + Chr(13)
    SQL = SQL + " 0 DIFEridas," + Chr(13)
    SQL = SQL + " 0 Suspensas," + Chr(13)
    SQL = SQL + " NVL (SUM (IcmsSt) ,0) IcmsSt," + Chr(13)
    SQL = SQL + " NVL (SUM (Outras) ,0) Outras" + Chr(13)
    SQL = SQL + " FROM   Vi_Dapi_Entradas" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaSel) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQL = SQL + " AND   Linha IN ('036','037','038','039','040','041')" + Chr(13)
    Set TblConsLoop = AbreTabela.SqlSELECT(SQL)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            Linha = 1
            For Linha = 1 To 11 Step 1
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Linha < 10 Then
                    Print #1, "0" + Trim(CStr(Linha));
                Else
                    Print #1, Trim(CStr(Linha));
                End If
                NumFormat = Round(TblConsLoop(Linha), 2) * 100
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Linha
            TblConsLoop.MoveNext
        Wend
    End If
    Set TblConsLoop = Nothing
    '***************************************************************************************************************************
    '********************************************* LINHA 43 ********************************************************************
    '***************************************************************************************************************************
    SQL = " " + Chr(13)
    SQL = SQL + " SELECT " + MSqlStr("043") + " Linha," + Chr(13)
    SQL = SQL + " NVL (SUM (ValorContabil) ,0) ValorContabil," + Chr(13)
    SQL = SQL + " NVL (SUM (BaseCalculoIcms) ,0) BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL (SUM (ImpostoIcms) ,0) ImpostoIcms," + Chr(13)
    SQL = SQL + " 0 Sem_Aproveitamento," + Chr(13)
    SQL = SQL + " NVL (SUM (IsentaSIcms) ,0) IsentaSIcms," + Chr(13)
    SQL = SQL + " 0 OutrasIcms," + Chr(13)                                                                                                            'Isentas/N.Tributadas
    SQL = SQL + " 0 Bc_Reduzida," + Chr(13)
    SQL = SQL + " 0 DIFEridas," + Chr(13)
    SQL = SQL + " 0 Suspensas," + Chr(13)
    SQL = SQL + " NVL (SUM (IcmsSt) ,0) IcmsSt," + Chr(13)
    SQL = SQL + " NVL (SUM (Outras) ,0) Outras" + Chr(13)
    SQL = SQL + " FROM   Vi_Dapi_Entradas" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaSel) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQL = SQL + " AND   Linha IN ('016','017','018','019','020','021','022','023','024'," + Chr(13)
    SQL = SQL + " '026','027','028','029','030','031','032','033','034'," + Chr(13)
    SQL = SQL + " '036','037','038','039','040','041')" + Chr(13)
    Set TblConsLoop = AbreTabela.SqlSELECT(SQL)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            Linha = 1
            For Linha = 1 To 11 Step 1
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Linha < 10 Then
                    Print #1, "0" + Trim(CStr(Linha));
                Else
                    Print #1, Trim(CStr(Linha));
                End If
               'Coluna 3-Imposto Creditado
                If Linha = 3 Then
                    NumFormat = Round(TblConsLoop(Linha) + Difsoma, 2) * 100
                Else
                    NumFormat = Round(TblConsLoop(Linha), 2) * 100
                End If
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Linha
            TblConsLoop.MoveNext
        Wend
    End If
    Set TblConsLoop = Nothing
    '***************************************************************************************************************************
    '********************************************* REGISTRO 10 SAIDAS **********************************************************
    '***************************************************************************************************************************
   ' Diferença entre a soma dos CFOP´s da tabela LivSaidaApu.ImpostoICMS e o campo LivResumoApuracao.Debito
    SQL = " " + Chr(13)
    SQL = SQL + " SELECT SUM (Imposto) FROM   (" + Chr(13)
    SQL = SQL + "  SELECT SUM (ImpostoIcms) *-1 Imposto " + Chr(13)
    SQL = SQL + "  FROM   Vi_Dapi_Saidas" + Chr(13)
    SQL = SQL + "  WHERE Empresa = " + MSqlStr(EmpresaSel) + Chr(13)
    SQL = SQL + "  AND   MesAno = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQL = SQL + "  AND   Linha IN ('044','045','046','047','048','049','050'," + Chr(13)
    SQL = SQL + "                '052','053','054','055','056','057','058'," + Chr(13)
    SQL = SQL + "                '060','061','062','063')" + Chr(13)
    SQL = SQL + "  UNION All " + Chr(13)
    SQL = SQL + "  SELECT Debito Imposto FROM   LivResumoApuracao " + Chr(13)
    SQL = SQL + "  WHERE EmpMesAno = " + MSqlStr(EmpresaSel + "-" + Mid(MesAnoDapi, 1, 2) + Mid(MesAnoDapi, 5, 2)) + Chr(13)
    SQL = SQL + " )" + Chr(13)
    Set TblConsDiferencas = AbreTabela.SqlSELECT(SQL)
    Difsoma = TblConsDiferencas(0)
    '***************************************************************************************************************************
    '********************************************* LINHA DE 44 A 50 ************************************************************
    '***************************************************************************************************************************
    SQL = " " + Chr(13)
    SQL = SQL + " SELECT * FROM   Vi_Dapi_Saidas" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaSel) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQL = SQL + " AND   Linha IN ('044','045','046','047','048','049','050')" + Chr(13)
    Set TblConsLoop = AbreTabela.SqlSELECT(SQL)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            Linha = 1
            For Linha = 1 To 10 Step 1
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Linha < 10 Then
                    Print #1, "0" + Trim(CStr(Linha));
                Else
                    Print #1, Trim(CStr(Linha));
                End If
               'Linha 044-Vendas-Coluna 3-Imposto Debitado
                If (TblConsLoop("Linha") = "044") And (Linha = 3) Then
                    NumFormat = Round(TblConsLoop(Linha) + Difsoma, 2) * 100
                Else
                    NumFormat = Round(TblConsLoop(Linha), 2) * 100
                End If
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Linha
            TblConsLoop.MoveNext
        Wend
    End If
    Set TblConsLoop = Nothing
    '***************************************************************************************************************************
    '********************************************* LINHA 51 ********************************************************************
    '***************************************************************************************************************************
    SQL = " " + Chr(13)
    SQL = SQL + " SELECT " + MSqlStr("051") + " Linha," + Chr(13)
    SQL = SQL + " NVL (SUM (ValorContabil) ,0) ValorContabil," + Chr(13)
    SQL = SQL + " NVL (SUM (BaseCalculoIcms) ,0) BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL (SUM (ImpostoIcms) ,0) ImpostoIcms," + Chr(13)
    SQL = SQL + " NVL (SUM (IsentaSIcms) ,0) IsentaSIcms," + Chr(13)
    SQL = SQL + " 0 OutrasIcms," + Chr(13)                                                                                                            'Isentas/N.Tributadas
    SQL = SQL + " 0 Bc_Reduzida," + Chr(13)
    SQL = SQL + " 0 DIFEridas," + Chr(13)
    SQL = SQL + " 0 Suspensas," + Chr(13)
    SQL = SQL + " NVL (SUM (IcmsSt) ,0) IcmsSt," + Chr(13)
    SQL = SQL + " NVL (SUM (Outras) ,0) Outras" + Chr(13)
    SQL = SQL + " FROM   Vi_Dapi_Saidas" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaSel) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQL = SQL + " AND   Linha IN ('044','045','046','047','048','049','050')" + Chr(13)
    Set TblConsLoop = AbreTabela.SqlSELECT(SQL)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            Linha = 1
            For Linha = 1 To 10 Step 1
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Linha < 10 Then
                    Print #1, "0" + Trim(CStr(Linha));
                Else
                    Print #1, Trim(CStr(Linha));
                End If
               'Coluna 3-Imposto Debitado
                If Linha = 3 Then
                    NumFormat = Round(TblConsLoop(Linha) + Difsoma, 2) * 100
                Else
                    NumFormat = Round(TblConsLoop(Linha), 2) * 100
                End If
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Linha
            TblConsLoop.MoveNext
        Wend
    End If
    Set TblConsLoop = Nothing
    '***************************************************************************************************************************
    '********************************************* LINHA DE 52 A 58 ************************************************************
    '***************************************************************************************************************************
    SQL = " " + Chr(13)
    SQL = SQL + " SELECT * FROM   Vi_Dapi_Saidas" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaSel) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQL = SQL + " AND   Linha IN ('052','053','054','055','056','057','058')" + Chr(13)
    Set TblConsLoop = AbreTabela.SqlSELECT(SQL)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            Linha = 1
            For Linha = 1 To 10 Step 1
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Linha < 10 Then
                    Print #1, "0" + Trim(CStr(Linha));
                Else
                    Print #1, Trim(CStr(Linha));
                End If
                NumFormat = Round(TblConsLoop(Linha), 2) * 100
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Linha
            TblConsLoop.MoveNext
        Wend
    End If
    Set TblConsLoop = Nothing
    '***************************************************************************************************************************
    '********************************************* LINHA 59 ********************************************************************
    '***************************************************************************************************************************
    SQL = " " + Chr(13)
    SQL = SQL + " SELECT " + MSqlStr("059") + " Linha," + Chr(13)
    SQL = SQL + " NVL (SUM (ValorContabil) ,0) ValorContabil," + Chr(13)
    SQL = SQL + " NVL (SUM (BaseCalculoIcms) ,0) BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL (SUM (ImpostoIcms) ,0) ImpostoIcms," + Chr(13)
    SQL = SQL + " NVL (SUM (IsentaSIcms) ,0) IsentaSIcms," + Chr(13)
    SQL = SQL + " 0 OutrasIcms," + Chr(13)                                                                                                            'Isentas/N.Tributadas
    SQL = SQL + " 0 Bc_Reduzida," + Chr(13)
    SQL = SQL + " 0 DIFEridas," + Chr(13)
    SQL = SQL + " 0 Suspensas," + Chr(13)
    SQL = SQL + " NVL (SUM (IcmsSt) ,0) IcmsSt," + Chr(13)
    SQL = SQL + " NVL (SUM (Outras) ,0) Outras" + Chr(13)
    SQL = SQL + " FROM   Vi_Dapi_Saidas" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaSel) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQL = SQL + " AND   Linha IN ('052','053','054','055','056','057','058')" + Chr(13)
    Set TblConsLoop = AbreTabela.SqlSELECT(SQL)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            Linha = 1
            For Linha = 1 To 10 Step 1
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Linha < 10 Then
                    Print #1, "0" + Trim(CStr(Linha));
                Else
                    Print #1, Trim(CStr(Linha));
                End If
                NumFormat = Round(TblConsLoop(Linha), 2) * 100
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Linha
            TblConsLoop.MoveNext
        Wend
    End If
    Set TblConsLoop = Nothing
    '***************************************************************************************************************************
    '********************************************* LINHA DE 60 A 63 ************************************************************
    '***************************************************************************************************************************
    SQL = " " + Chr(13)
    SQL = SQL + " SELECT * FROM   Vi_Dapi_Saidas" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaSel) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQL = SQL + " AND   Linha IN ('060','061','062','063')" + Chr(13)
    Set TblConsLoop = AbreTabela.SqlSELECT(SQL)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            Linha = 1
            For Linha = 1 To 10 Step 1
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Linha < 10 Then
                    Print #1, "0" + Trim(CStr(Linha));
                Else
                    Print #1, Trim(CStr(Linha));
                End If
                NumFormat = Round(TblConsLoop(Linha), 2) * 100
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Linha
            TblConsLoop.MoveNext
        Wend
    End If
    Set TblConsLoop = Nothing
    '***************************************************************************************************************************
    '********************************************* LINHA 64 ********************************************************************
    '***************************************************************************************************************************
    SQL = " " + Chr(13)
    SQL = SQL + " SELECT " + MSqlStr("064") + " Linha," + Chr(13)
    SQL = SQL + " NVL (SUM (ValorContabil) ,0) ValorContabil," + Chr(13)
    SQL = SQL + " NVL (SUM (BaseCalculoIcms) ,0) BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL (SUM (ImpostoIcms) ,0) ImpostoIcms," + Chr(13)
    SQL = SQL + " NVL (SUM (IsentaSIcms) ,0) IsentaSIcms," + Chr(13)
    SQL = SQL + " 0 OutrasIcms," + Chr(13)                                                                                                            'Isentas/N.Tributadas
    SQL = SQL + " 0 Bc_Reduzida," + Chr(13)
    SQL = SQL + " 0 DIFEridas," + Chr(13)
    SQL = SQL + " 0 Suspensas," + Chr(13)
    SQL = SQL + " NVL (SUM (IcmsSt) ,0) IcmsSt," + Chr(13)
    SQL = SQL + " NVL (SUM (Outras) ,0) Outras" + Chr(13)
    SQL = SQL + " FROM   Vi_Dapi_Saidas" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaSel) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQL = SQL + " AND   Linha IN ('060','061','062','063')" + Chr(13)
    Set TblConsLoop = AbreTabela.SqlSELECT(SQL)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            Linha = 1
            For Linha = 1 To 10 Step 1
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Linha < 10 Then
                    Print #1, "0" + Trim(CStr(Linha));
                Else
                    Print #1, Trim(CStr(Linha));
                End If
                NumFormat = Round(TblConsLoop(Linha), 2) * 100
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Linha
            TblConsLoop.MoveNext
        Wend
    End If
    Set TblConsLoop = Nothing
    '***************************************************************************************************************************
    '********************************************* LINHA 65 ********************************************************************
    '***************************************************************************************************************************
    SQL = " " + Chr(13)
    SQL = SQL + " SELECT " + MSqlStr("065") + " Linha," + Chr(13)
    SQL = SQL + " NVL (SUM (ValorContabil) ,0) ValorContabil," + Chr(13)
    SQL = SQL + " NVL (SUM (BaseCalculoIcms) ,0) BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL (SUM (ImpostoIcms) ,0) ImpostoIcms," + Chr(13)
    SQL = SQL + " NVL (SUM (IsentaSIcms) ,0) IsentaSIcms," + Chr(13)
    SQL = SQL + " 0 OutrasIcms," + Chr(13)                                                                                                            'Isentas/N.Tributadas
    SQL = SQL + " 0 Bc_Reduzida," + Chr(13)
    SQL = SQL + " 0 DIFEridas," + Chr(13)
    SQL = SQL + " 0 Suspensas," + Chr(13)
    SQL = SQL + " NVL (SUM (IcmsSt) ,0) IcmsSt," + Chr(13)
    SQL = SQL + " NVL (SUM (Outras) ,0) Outras" + Chr(13)
    SQL = SQL + " FROM   Vi_Dapi_Saidas" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(EmpresaSel) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQL = SQL + " AND   Linha IN ('044','045','046','047','048','049','050'," + Chr(13)
    SQL = SQL + "              '052','053','054','055','056','057','058'," + Chr(13)
    SQL = SQL + "              '060','061','062','063')" + Chr(13)
    Set TblConsLoop = AbreTabela.SqlSELECT(SQL)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            Linha = 1
            For Linha = 1 To 10 Step 1
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Linha < 10 Then
                    Print #1, "0" + Trim(CStr(Linha));
                Else
                    Print #1, Trim(CStr(Linha));
                End If
               'Coluna 3-Imposto Debitado
                If Linha = 3 Then
                    NumFormat = Round(TblConsLoop(Linha) + Difsoma, 2) * 100
                Else
                    NumFormat = Round(TblConsLoop(Linha), 2) * 100
                End If
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Linha
            TblConsLoop.MoveNext
        Wend
    End If
    Set TblConsLoop = Nothing
    '***************************************************************************************************************************
    '********************************************* REGISTRO 10 RESTANTE DAS LINHAS *********************************************
    '***************************************************************************************************************************
    SQL = " " + Chr(13)
    SQL = " SELECT * FROM   LivResumoApuracao" + Chr(13)
    SQL = SQL + " WHERE EmpMesAno = " + MSqlStr(EmpresaSel + "-" + Left(MesAnoDapi, 2) + Right(MesAnoDapi, 2)) + Chr(13)
    Set TblConsReg = AbreTabela.SqlSELECT(SQL)
    CreditoAjuste = TblConsReg("CreditoAjuste")
    DebitoAjuste = TblConsReg("DebitoAjuste")
    SaldoAnterior = TblConsReg("SaldoAnterior")
    Credito = TblConsReg("Credito")
    DebitoEstorno = TblConsReg("DebitoEstorno")
    SaldoCredor = TblConsReg("SaldoCredor")
    Debito = TblConsReg("Debito")
    CreditoEstorno = TblConsReg("CreditoEstorno")
    SaldoDevedor = TblConsReg("SaldoDevedor")
    Deducoes = TblConsReg("Deducoes")
    Set TblConsReg = Nothing
    For Linha = 66 To 118
        Print #1, "10";
        Print #1, InscEstadual;
        Print #1, AnoMesRef;
        Print #1, DiaUltRef;
        Print #1, DiaPriRef;
        If Linha = 71 Then
            Print #1, "071" + "00" + Format(CStr((Round(CreditoAjuste, 2) * 100)), "000000000000000")
        End If
        If Linha = 72 Then
            Print #1, "072" + "00" + Format(CStr((Round(CreditoAjuste, 2) * 100)), "000000000000000")
        End If
        If Linha = 74 Then
            Print #1, "074" + "00" + Format(CStr((Round(DebitoAjuste, 2) * 100)), "000000000000000")
        End If
        If Linha = 75 Then
            Print #1, "075" + "00" + Format(CStr((Round(DebitoAjuste, 2) * 100)), "000000000000000")
        End If
        If Linha = 87 Then
            Print #1, "087" + "00" + Format(CStr((Round(SaldoAnterior, 2) * 100)), "000000000000000")
        End If
        If Linha = 88 Then
            Print #1, "088" + "00" + Format(CStr((Round(Credito, 2) * 100)), "000000000000000")
        End If
        If Linha = 89 Then
           'Credito ajuste = registro 71
            Print #1, "089" + "00" + Format(CStr((Round(CreditoAjuste, 2) * 100)), "000000000000000")
        End If
        If Linha = 90 Then
            Print #1, "090" + "00" + Format(CStr((Round(DebitoEstorno, 2) * 100)), "000000000000000")
        End If
        If Linha = 91 Then
           'somatoria 87 + 88 + 89 + 90
            IcmsTotal = 0
            IcmsTotal = SaldoAnterior + Credito + CreditoAjuste + DebitoEstorno
            Print #1, "091" + "00" + Format(CStr((Round(IcmsTotal, 2) * 100)), "000000000000000")
        End If
        If Linha = 92 Then
            Print #1, "092" + "00" + Format(CStr((Round(SaldoCredor, 2) * 100)), "000000000000000")
        End If
        If Linha = 93 Then
            Print #1, "093" + "00" + Format(CStr((Round(Debito, 2) * 100)), "000000000000000")
        End If
        If Linha = 94 Then
            Print #1, "094" + "00" + Format(CStr((Round(DebitoAjuste, 2) * 100)), "000000000000000")
        End If
        If Linha = 95 Then
            Print #1, "095" + "00" + Format(CStr((Round(CreditoEstorno, 2) * 100)), "000000000000000")
        End If
        If Linha = 96 Then
           'somatoria 93 + 94 + 95
            IcmsTotal = 0
            IcmsTotal = Debito + DebitoAjuste + CreditoEstorno
            Print #1, "096" + "00" + Format(CStr((Round(IcmsTotal, 2) * 100)), "000000000000000")
        End If
        If Linha = 97 Then
            IcmsTotal = 0
            IcmsTotal = (Debito + DebitoAjuste + CreditoEstorno) - (SaldoAnterior + Credito + CreditoAjuste + DebitoEstorno)
            If (IcmsTotal < 0) Then
                IcmsTotal = 0
            End If
            Print #1, "097" + "00" + Format(CStr((Round(IcmsTotal, 2) * 100)), "000000000000000")
        End If
        If Linha = 98 Then
            Print #1, "098" + "00" + Format(CStr((Round(Deducoes, 2) * 100)), "000000000000000")
        End If
        If Linha = 99 Then
           'subtração 97-98
            IcmsTotal = IcmsTotal - Deducoes
            If (IcmsTotal < 0) Then
                IcmsTotal = 0
            End If
            Print #1, "099" + "00" + Format(CStr((Round(IcmsTotal, 2) * 100)), "000000000000000")
        End If
        If Linha = 105 Then
            Print #1, "105" + "00" + Format(CStr((Round(IcmsTotal, 2) * 100)), "000000000000000")
        End If
        If Linha = 115 Then
            Print #1, "115" + "00" + Format(CStr((Round(CDbl(TxtEmpregados.Text), 2) * 100)), "000000000000000")
        End If
        If Linha = 116 Then
            Print #1, "116" + "00" + Format(CStr((Round(CDbl(TxtFolha.Text), 2) * 100)), "000000000000000")
        End If
        If Linha = 117 Then
            Print #1, "117" + "00" + Format(CStr((Round(CDbl(TxtCofins.Text), 2) * 100)), "000000000000000")
        End If
        If Linha = 118 Then
            Print #1, "118" + "00" + Format(CStr((Round(CDbl(TxtEnergia.Text), 2) * 100)), "000000000000000")
        End If
        If Linha < 100 Then
            Print #1, "0" + Trim(CStr(Linha)) + "00000000000000000"
        End If
        If Linha >= 100 Then
            Print #1, Trim(CStr(Linha)) + "00000000000000000"
        End If
        Linha = Linha + 1
    Next Linha
    '***************************************************************************************************************************
    '********************************************* REGISTRO 20 *****************************************************************
    '***************************************************************************************************************************
   '    Print #1,"20";
   '    Print #1,InscEstadual;
   '    Print #1,AnoMesRef;
   '    Print #1,DiaUltRef;
   '    Print #1,DiaPriRef
    '***************************************************************************************************************************
    '********************************************* REGISTRO 21 *****************************************************************
    '***************************************************************************************************************************
   '    Print #1,"21";
   '    Print #1,InscEstadual;
   '    Print #1,AnoMesRef;
   '    Print #1,DiaUltRef;
   '    Print #1,DiaPriRef
    '***************************************************************************************************************************
    '********************************************* REGISTRO 22 *****************************************************************
    '***************************************************************************************************************************
   '    Print #1,"22";
   '    Print #1,InscEstadual;
   '    Print #1,AnoMesRef;
   '    Print #1,DiaUltRef;
   '    Print #1,DiaPriRef
    '***************************************************************************************************************************
    '********************************************* REGISTRO 23 *****************************************************************
    '***************************************************************************************************************************
   '    Print #1,"23";
   '    Print #1,InscEstadual;
   '    Print #1,AnoMesRef;
   '    Print #1,DiaUltRef;
   '    Print #1,DiaPriRef
    '***************************************************************************************************************************
    '********************************************* REGISTRO 24 *****************************************************************
    '***************************************************************************************************************************
   '    Print #1,"24";
   '    Print #1,InscEstadual;
   '    Print #1,AnoMesRef;
   '    Print #1,DiaUltRef;
   '    Print #1,DiaPriRef
    '***************************************************************************************************************************
    '********************************************* REGISTRO 25 *****************************************************************
    '***************************************************************************************************************************
   '    Print #1,"25";
   '    Print #1,InscEstadual;
   '    Print #1,AnoMesRef;
   '    Print #1,DiaUltRef;
   '    Print #1,DiaPriRef
    '***************************************************************************************************************************
    '********************************************* REGISTRO 27 *****************************************************************
    '***************************************************************************************************************************
   '    Print #1,"27";
   '    Print #1,InscEstadual;
   '    Print #1,AnoMesRef;
   '    Print #1,DiaUltRef;
   '    Print #1,DiaPriRef
    '***************************************************************************************************************************
    '********************************************* REGISTRO 28 *****************************************************************
    '***************************************************************************************************************************
   '    Print #1,"28";
   '    Print #1,InscEstadual;
   '    Print #1,AnoMesRef;
   '    Print #1,DiaUltRef;
   '    Print #1,DiaPriRef
    '***************************************************************************************************************************
    '********************************************* REGISTRO 29 *****************************************************************
    '***************************************************************************************************************************
   '    Print #1,"29";
   '    Print #1,InscEstadual;
   '    Print #1,AnoMesRef;
   '    Print #1,DiaUltRef;
   '    Print #1,DiaPriRef
    '***************************************************************************************************************************
    '********************************************* REGISTRO 33 *****************************************************************
    '***************************************************************************************************************************
   '    Print #1,"33";
   '    Print #1,InscEstadual;
   '    Print #1,AnoMesRef;
   '    Print #1,DiaUltRef;
   '    Print #1,DiaPriRef
    '***************************************************************************************************************************
    '********************************************* REGISTRO 34 *****************************************************************
    '***************************************************************************************************************************
   '    Print #1,"34";
   '    Print #1,InscEstadual;
   '    Print #1,AnoMesRef;
   '    Print #1,DiaUltRef;
   '    Print #1,DiaPriRef
    '***************************************************************************************************************************
    '********************************************* REGISTRO 35 *****************************************************************
    '***************************************************************************************************************************
   '    Print #1,"35";
   '    Print #1,InscEstadual;
   '    Print #1,AnoMesRef;
   '    Print #1,DiaUltRef;
   '    Print #1,DiaPriRef
    '***************************************************************************************************************************
    '********************************************* REGISTRO 99 *****************************************************************
    '***************************************************************************************************************************
    Print #1, "99";
    Print #1, InscEstadual;
    Print #1, AnoMesRef;
    Print #1, DiaUltRef;
    Print #1, DiaPriRef;
    Linha = Linha + 1
    teste = Format(Linha, "0000")
    Print #1, Format(Linha, "0000")
    '***************************************************************************************************************************
    '********************************************* FIM DE ARQUIVO **************************************************************
    '***************************************************************************************************************************
    Close #1
    '***************************************************************************************************************************
    Screen.MousePointer = 0
    '***************************************************************************************************************************
    MsgBox "Geração do arquivo concluída com sucesso."
    '***************************************************************************************************************************
    RetVal = Shell("NOTEPAD.exe " + Arq, vbMaximizedFocus)
End Sub
Private Sub CmdImpOkOld_Click()
    Dim Z As Integer
    Linha = 0
    '********************************************* Validação *********************************************************************
    If ListaEmpresaSelecionado.ListCount = 0 Then
        MsgBox "Escolha pelo menos uma empresa."
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    MesAnoDapi = Replace(TblWorkEmp("data"), "/", "")
    MesAnoDapi = Mid(MesAnoDapi, 3, 6)
    
'    SQL = ""
'    SQL = "SELECT COUNT(*) FROM VI_DAPI_ENTRADAS WHERE Empresa = " + MSqlStr(EmpresaSel) + " AND Mesano = " + MSqlStr(MesAnoDapi)
'    Set TblConsReg = AbreTabela.SqlSELECT(SQL)
'    If TblConsReg(0) = 0 Then
'        MsgBox "Antes de realizar essa operação é necessário fazer a apuração de ICMS."
'        Exit Sub
'    End If
'    Set TblConsReg = Nothing
    
    SQL = ""
    SQL = SQL + "SELECT SUM(Total) FROM ("
    SQL = SQL + "SELECT COUNT(*) AS Total FROM VI_DAPI_SAIDAS WHERE Empresa = " + MSqlStr(EmpresaSel) + " AND Mesano = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQL = SQL + "UNION" + Chr(13)
    SQL = SQL + "SELECT COUNT(*) AS Total FROM VI_DAPI_ENTRADAS WHERE Empresa = " + MSqlStr(EmpresaSel) + " AND Mesano = " + MSqlStr(MesAnoDapi) + ")"
    
    Set TblConsReg = AbreTabela.SqlSELECT(SQL)
    If TblConsReg(0) = 0 Then
        MsgBox "Antes de realizar essa operação é necessário fazer a apuração de ICMS."
        Exit Sub
    End If
    Set TblConsReg = Nothing
    
    If TxtEmpregados.Text = "" Then
        TxtEmpregados.Text = "0"
    End If
    
    If TxtFolha.Text = "" Then
        TxtFolha.Text = "0"
    End If
    
    If TxtCofins.Text = "" Then
        TxtCofins.Text = "0"
    End If
    
    If TxtEnergia.Text = "" Then
        TxtEnergia.Text = "0"
    End If
    '************************************************* Inicio do Registro *******************************************************
    SQL = ""
    SQL = "SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(EmpresaSel)
    Set TblConsEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    SQL = "SELECT RegTrib,CNAE FROM LivCadEmpresa WHERE Codigo = " + MSqlStr(EmpresaSel)
    Set TblConsLivEmpresa = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    For Axa = 1 To Len(TblConsEmpresa("Ie"))
        If Mid$(TblConsEmpresa("Ie"), Axa, 1) >= "0" And Mid$(TblConsEmpresa("Ie"), Axa, 1) <= "9" Then
            Cpo = Cpo + Mid$(TblConsEmpresa("Ie"), Axa, 1)
        End If
    Next Axa
    InscEstadual = Right$("000000000000" + Cpo, 12)
    '****************************************************************************************************************************
    For Axa = 1 To Len(TblConsEmpresa("Cnpj"))
        If Mid$(TblConsEmpresa("Cnpj"), Axa, 1) >= "0" And Mid$(TblConsEmpresa("Cnpj"), Axa, 1) <= "9" Then
            Cpo = Cpo + Mid$(TblConsEmpresa("Cnpj"), Axa, 1)
        End If
    Next Axa
    Cnpj = Right$("00000000000000" + Cpo, 14)
    '****************************************************************************************************************************
    SQL = "SELECT SUM(TOTAL) FROM (" + Chr(13)
    SQL = SQL + "SELECT COUNT (*) TOTAL" + Chr(13)
    SQL = SQL + "FROM LivEntradaApu" + Chr(13)
    SQL = SQL + "Union All" + Chr(13)
    SQL = SQL + "SELECT COUNT (*) TOTAL" + Chr(13)
    SQL = SQL + "FROM LivSaidaApu)"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Arq = TxtCaminho.Text
    '****************************************************************************************************************************
    Open Arq For Output As #1
    numc = Len(InscEstadual)
    If numc < 13 Then
    InscEstadual = "0" + InscEstadual
    End If
    '******************************************* Registro 00 *************************************************************************
    Print #1, "00";
    Print #1, InscEstadual;
    AnoMesRef = Format(TblWorkEmp("Data"), "YYYYMM")
    Print #1, AnoMesRef;
    DiaUltRef = Mid(MDataUlt(TblWorkEmp("data")), 1, 2)
    Print #1, DiaUltRef;
    DiaPriRef = Mid(MDataPri(TblWorkEmp("data")), 1, 2)
    Print #1, DiaPriRef;
    Print #1, "D1";
    If ChkDapiSub.Value = 1 Then
        Print #1, "S";
    Else
        Print #1, "N";
    End If
    Print #1, "000000000";
    Print #1, TblConsLivEmpresa("RegTrib");
    If ChkRegime.Value = 1 Then
        Print #1, "S";
    Else
        Print #1, "N";
    End If
    Print #1, Replace(TxtDataLimite.Text, "/", "");
    Print #1, "N";
    If TblCons(0) > 0 Then
        Print #1, "S";
    Else
        Print #1, "N";
    End If
    Print #1, "N";
    Print #1, TblConsLivEmpresa("CNAE") + "00";
    Print #1, "N"
    Linha = 1
    
    '***************************************** Registro 10 ENTRADAS ***************************************************************************
    
    ' Diferença entre a soma dos CFOP´s da tabela LivEntradaApu.ImpostoICMS e o campo LivResumoApuracao.Credito
    SQLDif = ""
    SQLDif = SQLDif + "SELECT SUM(IMPOSTO) FROM (    " + Chr(13)
    SQLDif = SQLDif + "  SELECT SUM(IMPOSTOICMS) * -1 IMPOSTO " + Chr(13)
    SQLDif = SQLDif + "  FROM VI_DAPI_ENTRADAS" + Chr(13)
    SQLDif = SQLDif + "  WHERE EMPRESA = " + MSqlStr(EmpresaSel) + Chr(13)
    SQLDif = SQLDif + "  AND MESANO = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQLDif = SQLDif + "  AND LINHA in ('016','017','018','019','020','021','022','023','024'," + Chr(13)
    SQLDif = SQLDif + "                '026','027','028','029','030','031','032','033','034'," + Chr(13)
    SQLDif = SQLDif + "                '036','037','038','039','040','041')" + Chr(13)
    SQLDif = SQLDif + "  UNION ALL " + Chr(13)
    SQLDif = SQLDif + "  SELECT CREDITO IMPOSTO FROM LIVRESUMOAPURACAO " + Chr(13)
    SQLDif = SQLDif + "  WHERE EMPMESANO =  " + MSqlStr(EmpresaSel + "-" + Mid(MesAnoDapi, 1, 2) + Mid(MesAnoDapi, 5, 2)) + Chr(13)
    SQLDif = SQLDif + " )"
    
    Set TblConsDiferencas = AbreTabela.SqlSELECT(SQLDif)
    Difsoma = TblConsDiferencas(0)
    
    ' *************** Linhas 16 a 24 *************************************
    SQLLoop = ""
    SQLLoop = SQLLoop + "SELECT * FROM VI_DAPI_ENTRADAS" + Chr(13)
    SQLLoop = SQLLoop + "WHERE EMPRESA = " + MSqlStr(EmpresaSel) + Chr(13)
    SQLLoop = SQLLoop + "AND MESANO = " + MSqlStr(MesAnoDapi)
    SQLLoop = SQLLoop + "AND LINHA in ('016','017','018','019','020','021','022','023','024')"
    
    Set TblConsLoop = AbreTabela.SqlSELECT(SQLLoop)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            Z = 1
            
            For Z = 1 To 11 Step 1
                            
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Z < 10 Then
                    Print #1, "0" + Trim(CStr(Z));
                Else
                    Print #1, Trim(CStr(Z));
                End If
                'Linha 016 - Compras - Coluna 3 - Imposto Creditado
                If (TblConsLoop("Linha") = "016") And (Z = 3) Then
                    NumFormat = Round(TblConsLoop(Z) + Difsoma, 2) * 100
                Else
                    NumFormat = Round(TblConsLoop(Z), 2) * 100
                End If
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Z
            TblConsLoop.MoveNext
        Wend
    
    End If
    
    Set TblConsLoop = Nothing
    
    ' *************** Linha 25 *************************************
    SQLLoop = ""
    SQLLoop = SQLLoop + "SELECT " + MSqlStr("025") + " LINHA," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(VALORCONTABIL),0) VALORCONTABIL," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(BASECALCULOICMS),0) BASECALCULOICMS," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(IMPOSTOICMS),0) IMPOSTOICMS," + Chr(13)
    SQLLoop = SQLLoop + "0 SEM_APROVEITAMENTO," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(ISENTASICMS),0) ISENTASICMS," + Chr(13)
    'Alterado em 19/04/2012 por: Junior
    'SQLLoop = SQLLoop + "NVL(SUM(OUTRASICMS),0) OUTRASICMS," + Chr(13)
    SQLLoop = SQLLoop + "0 OUTRASICMS," + Chr(13)                                     'Isentas/N.Tributadas
    SQLLoop = SQLLoop + "0 BC_REDUZIDA," + Chr(13)
    SQLLoop = SQLLoop + "0 DIFERIDAS," + Chr(13)
    SQLLoop = SQLLoop + "0 SUSPENSAS," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(ICMSST),0) ICMSST," + Chr(13)
    'Alterado em 19/04/2012 por: Junior
    'SQLLoop = SQLLoop + "0  OUTRAS  " + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(OUTRAS),0) OUTRAS" + Chr(13)
    SQLLoop = SQLLoop + "FROM VI_DAPI_ENTRADAS" + Chr(13)
    SQLLoop = SQLLoop + "WHERE EMPRESA = " + MSqlStr(EmpresaSel) + Chr(13)
    SQLLoop = SQLLoop + "AND MESANO = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQLLoop = SQLLoop + "AND LINHA in ('016','017','018','019','020','021','022','023','024')"
    
    Set TblConsLoop = AbreTabela.SqlSELECT(SQLLoop)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            Z = 1
            
            For Z = 1 To 11 Step 1
                            
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Z < 10 Then
                    Print #1, "0" + Trim(CStr(Z));
                Else
                    Print #1, Trim(CStr(Z));
                End If
                'Coluna 3 - Imposto Creditado
                If Z = 3 Then
                    NumFormat = Round(TblConsLoop(Z) + Difsoma, 2) * 100
                Else
                    NumFormat = Round(TblConsLoop(Z), 2) * 100
                End If
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Z
            TblConsLoop.MoveNext
        Wend
    
    End If
    
    Set TblConsLoop = Nothing
    
    ' *************** Linhas 26 a 34 *************************************
    SQLLoop = ""
    SQLLoop = SQLLoop + "SELECT * FROM VI_DAPI_ENTRADAS" + Chr(13)
    SQLLoop = SQLLoop + "WHERE EMPRESA = " + MSqlStr(EmpresaSel) + Chr(13)
    SQLLoop = SQLLoop + "AND MESANO = " + MSqlStr(MesAnoDapi)
    SQLLoop = SQLLoop + "AND LINHA in ('026','027','028','029','030','031','032','033','034')"
        
    Set TblConsLoop = AbreTabela.SqlSELECT(SQLLoop)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            Z = 1
            
            For Z = 1 To 11 Step 1
                            
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Z < 10 Then
                    Print #1, "0" + Trim(CStr(Z));
                Else
                    Print #1, Trim(CStr(Z));
                End If
                NumFormat = Round(TblConsLoop(Z), 2) * 100
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Z
            TblConsLoop.MoveNext
        Wend
    
    End If
    
    Set TblConsLoop = Nothing
    
    ' *************** Linha 35 *************************************
    SQLLoop = ""
    SQLLoop = SQLLoop + "SELECT " + MSqlStr("035") + " LINHA," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(VALORCONTABIL),0) VALORCONTABIL," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(BASECALCULOICMS),0) BASECALCULOICMS," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(IMPOSTOICMS),0) IMPOSTOICMS," + Chr(13)
    SQLLoop = SQLLoop + "0 SEM_APROVEITAMENTO," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(ISENTASICMS),0) ISENTASICMS," + Chr(13)
    'Alterado em 19/04/2012 por: Junior
    'SQLLoop = SQLLoop + "NVL(SUM(OUTRASICMS),0) OUTRASICMS," + Chr(13)
    SQLLoop = SQLLoop + "0 OUTRASICMS," + Chr(13)                                     'Isentas/N.Tributadas
    SQLLoop = SQLLoop + "0 BC_REDUZIDA," + Chr(13)
    SQLLoop = SQLLoop + "0 DIFERIDAS," + Chr(13)
    SQLLoop = SQLLoop + "0 SUSPENSAS," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(ICMSST),0) ICMSST," + Chr(13)
    'Alterado em 19/04/2012 por: Junior
    'SQLLoop = SQLLoop + "0  OUTRAS  " + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(OUTRAS),0) OUTRAS" + Chr(13)
    SQLLoop = SQLLoop + "FROM VI_DAPI_ENTRADAS" + Chr(13)
    SQLLoop = SQLLoop + "WHERE EMPRESA = " + MSqlStr(EmpresaSel) + Chr(13)
    SQLLoop = SQLLoop + "AND MESANO = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQLLoop = SQLLoop + "AND LINHA in ('026','027','028','029','030','031','032','033','034')"
    
    Set TblConsLoop = AbreTabela.SqlSELECT(SQLLoop)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            Z = 1
            
            For Z = 1 To 11 Step 1
                            
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Z < 10 Then
                    Print #1, "0" + Trim(CStr(Z));
                Else
                    Print #1, Trim(CStr(Z));
                End If
                NumFormat = Round(TblConsLoop(Z), 2) * 100
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Z
            TblConsLoop.MoveNext
        Wend
    
    End If
    
    Set TblConsLoop = Nothing
    
    ' *************** Linhas 36 a 41 *************************************
    SQLLoop = ""
    SQLLoop = SQLLoop + "SELECT * FROM VI_DAPI_ENTRADAS" + Chr(13)
    SQLLoop = SQLLoop + "WHERE EMPRESA = " + MSqlStr(EmpresaSel) + Chr(13)
    SQLLoop = SQLLoop + "AND MESANO = " + MSqlStr(MesAnoDapi)
    SQLLoop = SQLLoop + "AND LINHA in ('036','037','038','039','040','041')"
        
    Set TblConsLoop = AbreTabela.SqlSELECT(SQLLoop)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            Z = 1
            
            For Z = 1 To 11 Step 1
                            
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Z < 10 Then
                    Print #1, "0" + Trim(CStr(Z));
                Else
                    Print #1, Trim(CStr(Z));
                End If
                NumFormat = Round(TblConsLoop(Z), 2) * 100
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Z
            TblConsLoop.MoveNext
        Wend
    
    End If
    
    Set TblConsLoop = Nothing
    
    ' *************** Linha 42 *************************************
    SQLLoop = ""
    SQLLoop = SQLLoop + "SELECT " + MSqlStr("042") + " LINHA," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(VALORCONTABIL),0) VALORCONTABIL," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(BASECALCULOICMS),0) BASECALCULOICMS," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(IMPOSTOICMS),0) IMPOSTOICMS," + Chr(13)
    SQLLoop = SQLLoop + "0 SEM_APROVEITAMENTO," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(ISENTASICMS),0) ISENTASICMS," + Chr(13)
    'Alterado em 19/04/2012 por: Junior
    'SQLLoop = SQLLoop + "NVL(SUM(OUTRASICMS),0) OUTRASICMS," + Chr(13)
    SQLLoop = SQLLoop + "0 OUTRASICMS," + Chr(13)                                     'Isentas/N.Tributadas
    SQLLoop = SQLLoop + "0 BC_REDUZIDA," + Chr(13)
    SQLLoop = SQLLoop + "0 DIFERIDAS," + Chr(13)
    SQLLoop = SQLLoop + "0 SUSPENSAS," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(ICMSST),0) ICMSST," + Chr(13)
    'Alterado em 19/04/2012 por: Junior
    'SQLLoop = SQLLoop + "0  OUTRAS  " + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(OUTRAS),0) OUTRAS" + Chr(13)
    SQLLoop = SQLLoop + "FROM VI_DAPI_ENTRADAS" + Chr(13)
    SQLLoop = SQLLoop + "WHERE EMPRESA = " + MSqlStr(EmpresaSel) + Chr(13)
    SQLLoop = SQLLoop + "AND MESANO = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQLLoop = SQLLoop + "AND LINHA in ('036','037','038','039','040','041')"
    
    Set TblConsLoop = AbreTabela.SqlSELECT(SQLLoop)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            Z = 1
            
            For Z = 1 To 11 Step 1
                            
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Z < 10 Then
                    Print #1, "0" + Trim(CStr(Z));
                Else
                    Print #1, Trim(CStr(Z));
                End If
                NumFormat = Round(TblConsLoop(Z), 2) * 100
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Z
            TblConsLoop.MoveNext
        Wend
    
    End If
    
    Set TblConsLoop = Nothing
    
    ' *************** Linha 43 *************************************
    SQLLoop = ""
    SQLLoop = SQLLoop + "SELECT " + MSqlStr("043") + " LINHA," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(VALORCONTABIL),0) VALORCONTABIL," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(BASECALCULOICMS),0) BASECALCULOICMS," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(IMPOSTOICMS),0) IMPOSTOICMS," + Chr(13)
    SQLLoop = SQLLoop + "0 SEM_APROVEITAMENTO," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(ISENTASICMS),0) ISENTASICMS," + Chr(13)
    'Alterado em 19/04/2012 por: Junior
    'SQLLoop = SQLLoop + "NVL(SUM(OUTRASICMS),0) OUTRASICMS," + Chr(13)
    SQLLoop = SQLLoop + "0 OUTRASICMS," + Chr(13)                                     'Isentas/N.Tributadas
    SQLLoop = SQLLoop + "0 BC_REDUZIDA," + Chr(13)
    SQLLoop = SQLLoop + "0 DIFERIDAS," + Chr(13)
    SQLLoop = SQLLoop + "0 SUSPENSAS," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(ICMSST),0) ICMSST," + Chr(13)
    'Alterado em 19/04/2012 por: Junior
    'SQLLoop = SQLLoop + "0  OUTRAS  " + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(OUTRAS),0) OUTRAS" + Chr(13)
    SQLLoop = SQLLoop + "FROM VI_DAPI_ENTRADAS" + Chr(13)
    SQLLoop = SQLLoop + "WHERE EMPRESA = " + MSqlStr(EmpresaSel) + Chr(13)
    SQLLoop = SQLLoop + "AND MESANO = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQLLoop = SQLLoop + "AND LINHA in ('016','017','018','019','020','021','022','023','024'," + Chr(13)
    SQLLoop = SQLLoop + "'026','027','028','029','030','031','032','033','034'," + Chr(13)
    SQLLoop = SQLLoop + "'036','037','038','039','040','041')" + Chr(13)
    
    Set TblConsLoop = AbreTabela.SqlSELECT(SQLLoop)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            Z = 1
            
            For Z = 1 To 11 Step 1
                            
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Z < 10 Then
                    Print #1, "0" + Trim(CStr(Z));
                Else
                    Print #1, Trim(CStr(Z));
                End If
                'Coluna 3 - Imposto Creditado
                If Z = 3 Then
                    NumFormat = Round(TblConsLoop(Z) + Difsoma, 2) * 100
                Else
                    NumFormat = Round(TblConsLoop(Z), 2) * 100
                End If
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Z
            TblConsLoop.MoveNext
        Wend
    
    End If
    
    Set TblConsLoop = Nothing
    
    '****************************************** Registro 10 SAIDAS ********************************************************
    ' Diferença entre a soma dos CFOP´s da tabela LivSaidaApu.ImpostoICMS e o campo LivResumoApuracao.Debito
    SQLDif = ""
    SQLDif = SQLDif + "SELECT SUM(IMPOSTO) FROM (    " + Chr(13)
    SQLDif = SQLDif + "  SELECT SUM(IMPOSTOICMS) * -1 IMPOSTO " + Chr(13)
    SQLDif = SQLDif + "  FROM VI_DAPI_SAIDAS" + Chr(13)
    SQLDif = SQLDif + "  WHERE EMPRESA = " + MSqlStr(EmpresaSel) + Chr(13)
    SQLDif = SQLDif + "  AND MESANO = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQLDif = SQLDif + "  AND LINHA in ('044','045','046','047','048','049','050'," + Chr(13)
    SQLDif = SQLDif + "                '052','053','054','055','056','057','058'," + Chr(13)
    SQLDif = SQLDif + "                '060','061','062','063')" + Chr(13)
    SQLDif = SQLDif + "  UNION ALL " + Chr(13)
    SQLDif = SQLDif + "  SELECT DEBITO IMPOSTO FROM LIVRESUMOAPURACAO " + Chr(13)
    SQLDif = SQLDif + "  WHERE EMPMESANO =  " + MSqlStr(EmpresaSel + "-" + Mid(MesAnoDapi, 1, 2) + Mid(MesAnoDapi, 5, 2)) + Chr(13)
    SQLDif = SQLDif + " )"
    
    Set TblConsDiferencas = AbreTabela.SqlSELECT(SQLDif)
    Difsoma = TblConsDiferencas(0)
    
    ' *************** Linha de 44 a 50 *************************************
    SQLLoop = ""
    SQLLoop = SQLLoop + "SELECT * FROM VI_DAPI_SAIDAS" + Chr(13)
    SQLLoop = SQLLoop + "WHERE EMPRESA = " + MSqlStr(EmpresaSel) + Chr(13)
    SQLLoop = SQLLoop + "AND MESANO = " + MSqlStr(MesAnoDapi)
    SQLLoop = SQLLoop + "AND LINHA in ('044','045','046','047','048','049','050') " + Chr(13)
    
    Set TblConsLoop = AbreTabela.SqlSELECT(SQLLoop)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            
            Z = 1
            For Z = 1 To 10 Step 1
                
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Z < 10 Then
                    Print #1, "0" + Trim(CStr(Z));
                Else
                    Print #1, Trim(CStr(Z));
                End If
                'Linha 044 - Vendas - Coluna 3 - Imposto Debitado
                If (TblConsLoop("Linha") = "044") And (Z = 3) Then
                    NumFormat = Round(TblConsLoop(Z) + Difsoma, 2) * 100
                Else
                    NumFormat = Round(TblConsLoop(Z), 2) * 100
                End If
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Z
            TblConsLoop.MoveNext
        Wend
    
    End If
    
    Set TblConsLoop = Nothing
    
    ' *************** Linha 51 *************************************
    SQLLoop = ""
    SQLLoop = SQLLoop + "SELECT " + MSqlStr("051") + " LINHA," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(VALORCONTABIL),0) VALORCONTABIL," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(BASECALCULOICMS),0) BASECALCULOICMS," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(IMPOSTOICMS),0) IMPOSTOICMS," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(ISENTASICMS),0) ISENTASICMS," + Chr(13)
    'Alterado em 24/04/2012 por: Junior
    'SQLLoop = SQLLoop + "NVL(SUM(OUTRASICMS),0) OUTRASICMS," + Chr(13)
    SQLLoop = SQLLoop + "0 OUTRASICMS," + Chr(13)                                     'Isentas/N.Tributadas
    SQLLoop = SQLLoop + "0 BC_REDUZIDA," + Chr(13)
    SQLLoop = SQLLoop + "0 DIFERIDAS," + Chr(13)
    SQLLoop = SQLLoop + "0 SUSPENSAS," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(ICMSST),0) ICMSST," + Chr(13)
    'Alterado em 24/04/2012 por: Junior
    'SQLLoop = SQLLoop + "0  OUTRAS  " + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(OUTRAS),0) OUTRAS" + Chr(13)
    SQLLoop = SQLLoop + "FROM VI_DAPI_SAIDAS" + Chr(13)
    SQLLoop = SQLLoop + "WHERE EMPRESA = " + MSqlStr(EmpresaSel) + Chr(13)
    SQLLoop = SQLLoop + "AND MESANO = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQLLoop = SQLLoop + "AND LINHA in ('044','045','046','047','048','049','050')"
    
    Set TblConsLoop = AbreTabela.SqlSELECT(SQLLoop)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            
            Z = 1
            For Z = 1 To 10 Step 1
                
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Z < 10 Then
                    Print #1, "0" + Trim(CStr(Z));
                Else
                    Print #1, Trim(CStr(Z));
                End If
                'Coluna 3 - Imposto Debitado
                If Z = 3 Then
                    NumFormat = Round(TblConsLoop(Z) + Difsoma, 2) * 100
                Else
                    NumFormat = Round(TblConsLoop(Z), 2) * 100
                End If
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Z
            TblConsLoop.MoveNext
        Wend
    
    End If
    
    Set TblConsLoop = Nothing
    
    ' *************** Linha de 52 a 58 *************************************
    SQLLoop = ""
    SQLLoop = SQLLoop + "SELECT * FROM VI_DAPI_SAIDAS" + Chr(13)
    SQLLoop = SQLLoop + "WHERE EMPRESA = " + MSqlStr(EmpresaSel) + Chr(13)
    SQLLoop = SQLLoop + "AND MESANO = " + MSqlStr(MesAnoDapi)
    SQLLoop = SQLLoop + "AND LINHA in ('052','053','054','055','056','057','058') " + Chr(13)
    
    Set TblConsLoop = AbreTabela.SqlSELECT(SQLLoop)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            
            Z = 1
            For Z = 1 To 10 Step 1
                
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Z < 10 Then
                    Print #1, "0" + Trim(CStr(Z));
                Else
                    Print #1, Trim(CStr(Z));
                End If
                NumFormat = Round(TblConsLoop(Z), 2) * 100
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Z
            TblConsLoop.MoveNext
        Wend
    
    End If
    
    Set TblConsLoop = Nothing
    
    ' *************** Linha 59 *************************************
    SQLLoop = ""
    SQLLoop = SQLLoop + "SELECT " + MSqlStr("059") + " LINHA," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(VALORCONTABIL),0) VALORCONTABIL," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(BASECALCULOICMS),0) BASECALCULOICMS," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(IMPOSTOICMS),0) IMPOSTOICMS," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(ISENTASICMS),0) ISENTASICMS," + Chr(13)
    'Alterado em 24/04/2012 por: Junior
    'SQLLoop = SQLLoop + "NVL(SUM(OUTRASICMS),0) OUTRASICMS," + Chr(13)
    SQLLoop = SQLLoop + "0 OUTRASICMS," + Chr(13)                                     'Isentas/N.Tributadas
    SQLLoop = SQLLoop + "0 BC_REDUZIDA," + Chr(13)
    SQLLoop = SQLLoop + "0 DIFERIDAS," + Chr(13)
    SQLLoop = SQLLoop + "0 SUSPENSAS," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(ICMSST),0) ICMSST," + Chr(13)
    'Alterado em 24/04/2012 por: Junior
    'SQLLoop = SQLLoop + "0  OUTRAS  " + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(OUTRAS),0) OUTRAS" + Chr(13)
    SQLLoop = SQLLoop + "FROM VI_DAPI_SAIDAS" + Chr(13)
    SQLLoop = SQLLoop + "WHERE EMPRESA = " + MSqlStr(EmpresaSel) + Chr(13)
    SQLLoop = SQLLoop + "AND MESANO = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQLLoop = SQLLoop + "AND LINHA in ('052','053','054','055','056','057','058')"
    
    Set TblConsLoop = AbreTabela.SqlSELECT(SQLLoop)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            
            Z = 1
            For Z = 1 To 10 Step 1
                
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Z < 10 Then
                    Print #1, "0" + Trim(CStr(Z));
                Else
                    Print #1, Trim(CStr(Z));
                End If
                NumFormat = Round(TblConsLoop(Z), 2) * 100
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Z
            TblConsLoop.MoveNext
        Wend
    
    End If
    
    Set TblConsLoop = Nothing
    
    
    ' *************** Linha de 60 a 63 *************************************
    SQLLoop = ""
    SQLLoop = SQLLoop + "SELECT * FROM VI_DAPI_SAIDAS" + Chr(13)
    SQLLoop = SQLLoop + "WHERE EMPRESA = " + MSqlStr(EmpresaSel) + Chr(13)
    SQLLoop = SQLLoop + "AND MESANO = " + MSqlStr(MesAnoDapi)
    SQLLoop = SQLLoop + "AND LINHA in ('060','061','062','063') " + Chr(13)
    
    Set TblConsLoop = AbreTabela.SqlSELECT(SQLLoop)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            
            Z = 1
            For Z = 1 To 10 Step 1
                
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Z < 10 Then
                    Print #1, "0" + Trim(CStr(Z));
                Else
                    Print #1, Trim(CStr(Z));
                End If
                NumFormat = Round(TblConsLoop(Z), 2) * 100
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Z
            TblConsLoop.MoveNext
        Wend
    
    End If
    
    Set TblConsLoop = Nothing
    
    ' *************** Linha 64 *************************************
    SQLLoop = ""
    SQLLoop = SQLLoop + "SELECT " + MSqlStr("064") + " LINHA," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(VALORCONTABIL),0) VALORCONTABIL," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(BASECALCULOICMS),0) BASECALCULOICMS," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(IMPOSTOICMS),0) IMPOSTOICMS," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(ISENTASICMS),0) ISENTASICMS," + Chr(13)
    'Alterado em 24/04/2012 por: Junior
    'SQLLoop = SQLLoop + "NVL(SUM(OUTRASICMS),0) OUTRASICMS," + Chr(13)
    SQLLoop = SQLLoop + "0 OUTRASICMS," + Chr(13)                                     'Isentas/N.Tributadas
    SQLLoop = SQLLoop + "0 BC_REDUZIDA," + Chr(13)
    SQLLoop = SQLLoop + "0 DIFERIDAS," + Chr(13)
    SQLLoop = SQLLoop + "0 SUSPENSAS," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(ICMSST),0) ICMSST," + Chr(13)
    'Alterado em 24/04/2012 por: Junior
    'SQLLoop = SQLLoop + "0  OUTRAS  " + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(OUTRAS),0) OUTRAS" + Chr(13)
    SQLLoop = SQLLoop + "FROM VI_DAPI_SAIDAS" + Chr(13)
    SQLLoop = SQLLoop + "WHERE EMPRESA = " + MSqlStr(EmpresaSel) + Chr(13)
    SQLLoop = SQLLoop + "AND MESANO = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQLLoop = SQLLoop + "AND LINHA in ('060','061','062','063')"
    
    Set TblConsLoop = AbreTabela.SqlSELECT(SQLLoop)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            
            Z = 1
            For Z = 1 To 10 Step 1
                
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Z < 10 Then
                    Print #1, "0" + Trim(CStr(Z));
                Else
                    Print #1, Trim(CStr(Z));
                End If
                NumFormat = Round(TblConsLoop(Z), 2) * 100
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Z
            TblConsLoop.MoveNext
        Wend
    
    End If
    
    Set TblConsLoop = Nothing
    
    ' *************** Linha 65 *************************************
    SQLLoop = ""
    SQLLoop = SQLLoop + "SELECT " + MSqlStr("065") + " LINHA," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(VALORCONTABIL),0) VALORCONTABIL," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(BASECALCULOICMS),0) BASECALCULOICMS," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(IMPOSTOICMS),0) IMPOSTOICMS," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(ISENTASICMS),0) ISENTASICMS," + Chr(13)
    'Alterado em 24/04/2012 por: Junior
    'SQLLoop = SQLLoop + "NVL(SUM(OUTRASICMS),0) OUTRASICMS," + Chr(13)
    SQLLoop = SQLLoop + "0 OUTRASICMS," + Chr(13)                                     'Isentas/N.Tributadas
    SQLLoop = SQLLoop + "0 BC_REDUZIDA," + Chr(13)
    SQLLoop = SQLLoop + "0 DIFERIDAS," + Chr(13)
    SQLLoop = SQLLoop + "0 SUSPENSAS," + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(ICMSST),0) ICMSST," + Chr(13)
    'Alterado em 24/04/2012 por: Junior
    'SQLLoop = SQLLoop + "0  OUTRAS  " + Chr(13)
    SQLLoop = SQLLoop + "NVL(SUM(OUTRAS),0) OUTRAS" + Chr(13)
    SQLLoop = SQLLoop + "FROM VI_DAPI_SAIDAS" + Chr(13)
    SQLLoop = SQLLoop + "WHERE EMPRESA = " + MSqlStr(EmpresaSel) + Chr(13)
    SQLLoop = SQLLoop + "AND MESANO = " + MSqlStr(MesAnoDapi) + Chr(13)
    SQLLoop = SQLLoop + "AND LINHA in ('044','045','046','047','048','049','050'," + Chr(13)
    SQLLoop = SQLLoop + "              '052','053','054','055','056','057','058'," + Chr(13)
    SQLLoop = SQLLoop + "              '060','061','062','063')" + Chr(13)
    
    Set TblConsLoop = AbreTabela.SqlSELECT(SQLLoop)
    If Not TblConsLoop.EOF Then
        TblConsLoop.MoveFirst
        While Not TblConsLoop.EOF
            
            Z = 1
            For Z = 1 To 10 Step 1
                
                Print #1, "10";
                Print #1, InscEstadual;
                Print #1, AnoMesRef;
                Print #1, DiaUltRef;
                Print #1, DiaPriRef;
                Print #1, TblConsLoop("Linha");
                If Z < 10 Then
                    Print #1, "0" + Trim(CStr(Z));
                Else
                    Print #1, Trim(CStr(Z));
                End If
                'Coluna 3 - Imposto Debitado
                If Z = 3 Then
                    NumFormat = Round(TblConsLoop(Z) + Difsoma, 2) * 100
                Else
                    NumFormat = Round(TblConsLoop(Z), 2) * 100
                End If
                StrFormat = Format(NumFormat, "000000000000000")
                Print #1, StrFormat
                Linha = Linha + 1
            Next Z
            TblConsLoop.MoveNext
        Wend
    
    End If
    
    Set TblConsLoop = Nothing
        
    '********************************************* Registro 10 Restante das linhas *********************************************
    SQLReg = ""
    SQLReg = "SELECT * FROM LivResumoApuracao" + Chr(13)
    SQLReg = SQLReg + " WHERE EmpMesAno = " + MSqlStr(EmpresaSel + "-" + Left(MesAnoDapi, 2) + Right(MesAnoDapi, 2))
    Set TblConsReg = AbreTabela.SqlSELECT(SQLReg)
        
    CreditoAjuste = TblConsReg("CreditoAjuste")
    DebitoAjuste = TblConsReg("DebitoAjuste")
    SaldoAnterior = TblConsReg("SaldoAnterior")
    Credito = TblConsReg("Credito")
    DebitoEstorno = TblConsReg("DebitoEstorno")
    SaldoCredor = TblConsReg("SaldoCredor")
    Debito = TblConsReg("Debito")
    CreditoEstorno = TblConsReg("CreditoEstorno")
    SaldoDevedor = TblConsReg("SaldoDevedor")
    Deducoes = TblConsReg("Deducoes")
        
    Set TblConsReg = Nothing
               
    For Z = 66 To 118
        Print #1, "10";
        Print #1, InscEstadual;
        Print #1, AnoMesRef;
        Print #1, DiaUltRef;
        Print #1, DiaPriRef;
        
        If Z = 71 Then

            Print #1, "071" + "00" + Format(CStr((Round(CreditoAjuste, 2) * 100)), "000000000000000")
        
        ElseIf Z = 72 Then

            Print #1, "072" + "00" + Format(CStr((Round(CreditoAjuste, 2) * 100)), "000000000000000")
            
        ElseIf Z = 74 Then

            Print #1, "074" + "00" + Format(CStr((Round(DebitoAjuste, 2) * 100)), "000000000000000")
        
        ElseIf Z = 75 Then
            
            Print #1, "075" + "00" + Format(CStr((Round(DebitoAjuste, 2) * 100)), "000000000000000")
            
        ElseIf Z = 87 Then
            
            Print #1, "087" + "00" + Format(CStr((Round(SaldoAnterior, 2) * 100)), "000000000000000")
                    
        ElseIf Z = 88 Then
                
            Print #1, "088" + "00" + Format(CStr((Round(Credito, 2) * 100)), "000000000000000")
        
        ElseIf Z = 89 Then
            'Credito ajuste =  registro 71
            Print #1, "089" + "00" + Format(CStr((Round(CreditoAjuste, 2) * 100)), "000000000000000")
            
        ElseIf Z = 90 Then

            Print #1, "090" + "00" + Format(CStr((Round(DebitoEstorno, 2) * 100)), "000000000000000")
            
        ElseIf Z = 91 Then
            'somatoria 87 + 88 + 89 + 90
            IcmsTotal = 0
            IcmsTotal = SaldoAnterior + Credito + CreditoAjuste + DebitoEstorno
            Print #1, "091" + "00" + Format(CStr((Round(IcmsTotal, 2) * 100)), "000000000000000")
        
        ElseIf Z = 92 Then
            
            Print #1, "092" + "00" + Format(CStr((Round(SaldoCredor, 2) * 100)), "000000000000000")
            
        ElseIf Z = 93 Then
            
            Print #1, "093" + "00" + Format(CStr((Round(Debito, 2) * 100)), "000000000000000")
        
        ElseIf Z = 94 Then
            
            Print #1, "094" + "00" + Format(CStr((Round(DebitoAjuste, 2) * 100)), "000000000000000")
        
        ElseIf Z = 95 Then
        
            Print #1, "095" + "00" + Format(CStr((Round(CreditoEstorno, 2) * 100)), "000000000000000")
        
        ElseIf Z = 96 Then
        
            'somatoria 93 +94 + 95
            IcmsTotal = 0
            IcmsTotal = Debito + DebitoAjuste + CreditoEstorno
            Print #1, "096" + "00" + Format(CStr((Round(IcmsTotal, 2) * 100)), "000000000000000")
            
        ElseIf Z = 97 Then
            IcmsTotal = 0
            IcmsTotal = (Debito + DebitoAjuste + CreditoEstorno) - (SaldoAnterior + Credito + CreditoAjuste + DebitoEstorno)
            If (IcmsTotal < 0) Then
                IcmsTotal = 0
            End If
            Print #1, "097" + "00" + Format(CStr((Round(IcmsTotal, 2) * 100)), "000000000000000")
            
        ElseIf Z = 98 Then
            
            Print #1, "098" + "00" + Format(CStr((Round(Deducoes, 2) * 100)), "000000000000000")

        ElseIf Z = 99 Then
            
            'subtração 97 - 98
            IcmsTotal = IcmsTotal - Deducoes
            If (IcmsTotal < 0) Then
                IcmsTotal = 0
            End If
            Print #1, "099" + "00" + Format(CStr((Round(IcmsTotal, 2) * 100)), "000000000000000")
            
        ElseIf Z = 105 Then
        
            Print #1, "105" + "00" + Format(CStr((Round(IcmsTotal, 2) * 100)), "000000000000000")
            
        ElseIf Z = 115 Then
            
            Print #1, "115" + "00" + Format(CStr((Round(CDbl(TxtEmpregados.Text), 2) * 100)), "000000000000000")
        
        ElseIf Z = 116 Then
            
            Print #1, "116" + "00" + Format(CStr((Round(CDbl(TxtFolha.Text), 2) * 100)), "000000000000000")
        
        ElseIf Z = 117 Then
        
            Print #1, "117" + "00" + Format(CStr((Round(CDbl(TxtCofins.Text), 2) * 100)), "000000000000000")
        
        ElseIf Z = 118 Then
        
            Print #1, "118" + "00" + Format(CStr((Round(CDbl(TxtEnergia.Text), 2) * 100)), "000000000000000")
                                   
        ElseIf Z < 100 Then
            Print #1, "0" + Trim(CStr(Z)) + "00000000000000000"
        ElseIf Z >= 100 Then
            Print #1, Trim(CStr(Z)) + "00000000000000000"
        End If
        Linha = Linha + 1
    Next Z
'    '************************************************** Registro 20 ******************************************************
'    Print #1, "20";
'    Print #1, InscEstadual;
'    Print #1, AnoMesRef;
'    Print #1, DiaUltRef;
'    Print #1, DiaPriRef
'
'    '************************************************** Registro 21 ******************************************************'
'    Print #1, "21";
'    Print #1, InscEstadual;
'    Print #1, AnoMesRef;
'    Print #1, DiaUltRef;
'    Print #1, DiaPriRef
'    '************************************************** Registro 22 ******************************************************
'    Print #1, "22";
'    Print #1, InscEstadual;
'    Print #1, AnoMesRef;
'    Print #1, DiaUltRef;
'    Print #1, DiaPriRef
'    '************************************************** Registro 23 ******************************************************
'    Print #1, "23";
'    Print #1, InscEstadual;
'    Print #1, AnoMesRef;
'    Print #1, DiaUltRef;
'    Print #1, DiaPriRef
'    '************************************************** Registro 24 ******************************************************
'    Print #1, "24";
'    Print #1, InscEstadual;
'    Print #1, AnoMesRef;
'    Print #1, DiaUltRef;
'    Print #1, DiaPriRef
'    '************************************************** Registro 25 ******************************************************
'    Print #1, "25";
'    Print #1, InscEstadual;
'    Print #1, AnoMesRef;
'    Print #1, DiaUltRef;
'    Print #1, DiaPriRef
'    '************************************************** Registro 27 ******************************************************
'    Print #1, "27";
'    Print #1, InscEstadual;
'    Print #1, AnoMesRef;
'    Print #1, DiaUltRef;
'    Print #1, DiaPriRef
'    '************************************************** Registro 28 ******************************************************
'    Print #1, "28";
'    Print #1, InscEstadual;
'    Print #1, AnoMesRef;
'    Print #1, DiaUltRef;
'    Print #1, DiaPriRef
'    '************************************************** Registro 29 ******************************************************
'    Print #1, "29";
'    Print #1, InscEstadual;
'    Print #1, AnoMesRef;
'    Print #1, DiaUltRef;
'    Print #1, DiaPriRef
'    '************************************************** Registro 33 ******************************************************
'    Print #1, "33";
'    Print #1, InscEstadual;
'    Print #1, AnoMesRef;
'    Print #1, DiaUltRef;
'    Print #1, DiaPriRef
'    '************************************************** Registro 34 ******************************************************
'    Print #1, "34";
'    Print #1, InscEstadual;
'    Print #1, AnoMesRef;
'    Print #1, DiaUltRef;
'    Print #1, DiaPriRef
'    '************************************************** Registro 35 ******************************************************
'    Print #1, "35";
'    Print #1, InscEstadual;
'    Print #1, AnoMesRef;
'    Print #1, DiaUltRef;
'    Print #1, DiaPriRef
    '************************************************** Registro 99 ******************************************************
    Print #1, "99";
    Print #1, InscEstadual;
    Print #1, AnoMesRef;
    Print #1, DiaUltRef;
    Print #1, DiaPriRef;
    Linha = Linha + 1
    teste = Format(Linha, "0000")
    Print #1, Format(Linha, "0000")
    
    '************************************************** Fim de arquivo ******************************************************
    
    Close #1
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    MsgBox "Geração do arquivo concluída com sucesso."
    '****************************************************************************************************************************
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)

End Sub

Private Sub TxtCofins_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys " {TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataLimite_LostFocus()
    If TxtDataLimite.Text <> "00/00/0000" Then
        DifData = DateDiff("d", MDataUlt(TblWorkEmp("Data")), TxtDataLimite.Text)
    End If
    If DifData < 0 And TxtDataLimite.Text <> "00/00/0000" Then
        MsgBox "A Data deve ser maior que a Data atual"
        TxtDataLimite.SetFocus
    End If
End Sub
Private Sub CmdTodosEmpresa_Click()
    For A = 0 To ListaEmpresa.ListCount - 1
        ListaEmpresaSelecionado.AddItem (ListaEmpresa.List(A))
    Next A
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.SetFocus
End Sub
Private Sub CmdNenhumEmpresa_Click()
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        ListaEmpresa.AddItem (ListaEmpresaSelecionado.List(A))
    Next A
    ListaEmpresaSelecionado.Clear
    ListaEmpresa.SetFocus
End Sub
Private Sub ListaEmpresa_DblClick()
    Lista = ListaEmpresa
    If Lista = "" Then Exit Sub
    ListaEmpresaSelecionado.AddItem (Lista)
    EmpresaSel = Mid(Lista, 1, 2)
    TxtCaminho.Text = "F:\DAPI\DAPI" + "-" + EmpresaSel + "-" + Replace(Mid(TblWorkEmp("Data"), 4, 7), "/", "") + ".TXT"
    CaminhoGeraTxt = UCase("DAPI" + "-" + EmpresaSel + "-" + Replace(Mid(TblWorkEmp("Data"), 4, 7), "/", "") + ".TXT")
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEmpresa.ListCount - 1
        If ListaEmpresa.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEmpresa.List(A)
        End If
    Next A
    ListaEmpresa.Clear
    For A = 1 To AA
        ListaEmpresa.AddItem (Cpo(A))
    Next A
    ListaEmpresa.SetFocus
    ListaEmpresa.Enabled = False
End Sub
Private Sub ListaEmpresaSelecionado_DblClick()
    Lista = ListaEmpresaSelecionado
    If Lista = "" Then Exit Sub
    ListaEmpresa.AddItem (Lista)
    TxtCaminho = "F:\DAPI.TXT"
    CaminhoGeraTxt = UCase("DAPI.TXT")
    Dim Cpo(9999)
    AA = 0
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        If ListaEmpresaSelecionado.List(A) <> Lista Then
            AA = AA + 1
            Cpo(AA) = ListaEmpresaSelecionado.List(A)
        End If
    Next A
    ListaEmpresaSelecionado.Clear
    For A = 1 To AA
        ListaEmpresaSelecionado.AddItem (Cpo(A))
    Next A
    ListaEmpresaSelecionado.SetFocus
    ListaEmpresa.Enabled = True
End Sub
Private Sub TxtCaminho_LostFocus()
    TxtCaminho.BackColor = &H80000005
    Arq = TxtCaminho + "DAPI.TXT"
    Open Arq For Output As #1
    Print #1, TxtCaminho
    Close #1
End Sub
Private Sub TxtEmpregados_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys " {TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtEnergia_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys " {TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtFolha_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys " {TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub CmdBusCam_Click()
    FocoPoint = True
    Set Foco = Me.TxtCaminho
    FrmCaminho.Show
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub


