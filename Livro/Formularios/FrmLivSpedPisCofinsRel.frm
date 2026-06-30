VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmLivSpedPisCofinsRel 
   Caption         =   "Relatorio de Apuração  do Sped Pis Cofins"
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
   Icon            =   "FrmLivSpedPisCofinsRel.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6315
      Left            =   0
      TabIndex        =   0
      Top             =   30
      Width           =   11415
      Begin VB.CheckBox ChkRel 
         Caption         =   "Cfop x Cst - Produtos (Somente Saídas)"
         Height          =   210
         Index           =   6
         Left            =   1800
         TabIndex        =   11
         Top             =   4300
         Value           =   1  'Checked
         Width           =   5500
      End
      Begin VB.CheckBox ChkRel 
         Caption         =   "Cfop x Cst (Somente Saídas)"
         Height          =   210
         Index           =   5
         Left            =   1800
         TabIndex        =   10
         Top             =   4000
         Value           =   1  'Checked
         Width           =   5500
      End
      Begin VB.CheckBox ChkRel 
         Caption         =   " Relatorio CodCred"
         Height          =   210
         Index           =   4
         Left            =   1800
         TabIndex        =   9
         Top             =   3700
         Value           =   1  'Checked
         Width           =   5500
      End
      Begin VB.CheckBox ChkRel 
         Caption         =   " Relatorio BaseCred"
         Height          =   210
         Index           =   3
         Left            =   1800
         TabIndex        =   8
         Top             =   3400
         Value           =   1  'Checked
         Width           =   5500
      End
      Begin VB.CheckBox ChkRel 
         Caption         =   " Relatorio Origem"
         Height          =   210
         Index           =   2
         Left            =   1800
         TabIndex        =   7
         Top             =   3100
         Value           =   1  'Checked
         Width           =   5500
      End
      Begin VB.CheckBox ChkRel 
         Caption         =   "Relatorio NatRec"
         Height          =   210
         Index           =   1
         Left            =   1800
         TabIndex        =   6
         Top             =   2800
         Value           =   1  'Checked
         Width           =   5500
      End
      Begin VB.CheckBox ChkRel 
         Caption         =   "Relatorio Apuração"
         Height          =   210
         Index           =   0
         Left            =   1800
         TabIndex        =   5
         Top             =   2500
         Value           =   1  'Checked
         Width           =   5500
      End
      Begin Threed.SSCommand CmdCancel 
         Height          =   1000
         Left            =   5730
         TabIndex        =   1
         ToolTipText     =   "Sair"
         Top             =   5100
         Width           =   5595
         _Version        =   65536
         _ExtentX        =   9869
         _ExtentY        =   1764
         _StockProps     =   78
         Caption         =   "&Sair"
         Outline         =   0   'False
         Picture         =   "FrmLivSpedPisCofinsRel.frx":08CA
      End
      Begin Threed.SSCommand CmdImpOk 
         Height          =   1000
         Index           =   2
         Left            =   120
         TabIndex        =   2
         ToolTipText     =   "Gerar Arquivo "
         Top             =   5100
         Width           =   5595
         _Version        =   65536
         _ExtentX        =   9869
         _ExtentY        =   1764
         _StockProps     =   78
         Caption         =   "&Relatório"
         Outline         =   0   'False
         Picture         =   "FrmLivSpedPisCofinsRel.frx":0BE4
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   10860
         Top             =   5820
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
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   2000
         Left            =   9000
         Picture         =   "FrmLivSpedPisCofinsRel.frx":0EFE
         Stretch         =   -1  'True
         Top             =   500
         Width           =   2000
      End
      Begin VB.Label LblData 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         BackColor       =   &H00D77800&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   270
         Left            =   5640
         TabIndex        =   4
         Top             =   4620
         Width           =   60
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         Caption         =   " A EMISSÃO DESTE RELATÓRIO SÓ DEVERÁ SER EFETUADA APÓS A GERAÇÃO DA APURAÇÃO E CALCULO DO PIS E COFINS ..."
         BeginProperty Font 
            Name            =   "Century Gothic"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00D77800&
         Height          =   1575
         Left            =   540
         TabIndex        =   3
         Top             =   810
         Width           =   6375
      End
   End
End
Attribute VB_Name = "FrmLivSpedPisCofinsRel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim DataIni As String
Dim DataFim As String
Dim Empresas As String
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    LblData = "Periodo : " + Replace(Left(Transfer, 20), " ", " a ")
    DataIni = Left(Transfer, 10)
    DataFim = Mid(Transfer, 12, 10)
    Empresas = Mid(Transfer, 27)
End Sub
Private Sub CmdImpOK_Click(Index As Integer)
    '*****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '*****************************************************************************************************************************
    Titulo = Me.Caption
    '*****************************************************************************************************************************
    Me.Caption = "Totalizando Apuracao": DoEvents
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivSpedPisCofinsApurRel"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivSpedPisCofinsApurRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa                 VARCHAR2(2)  ," + Chr(13)
    SQL = SQL + " TotalDebPis             NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " TotalCredPis            NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " ApuradoPis              NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " TotalDebCofins          NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " TotalCredCofins         NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " ApuradoCofins           NUMBER(16,4) )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " INSERT INTO  " + "T" + UsuarioCodigo + "_LivSpedPisCofinsApurRel" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Empresa, " + Chr(13)
    SQL = SQL + " Sum(TotalDebPis) AS TotalDebPis," + Chr(13)
    SQL = SQL + " Sum(TotalCredPis) AS TotalCredPis," + Chr(13)
    SQL = SQL + " Sum(ApuradoPis) AS ApuradoPis," + Chr(13)
    SQL = SQL + " Sum(TotalDebCofins) AS TotalDebCofins," + Chr(13)
    SQL = SQL + " Sum(TotalCredCofins) AS TotalCredCofins," + Chr(13)
    SQL = SQL + " Sum(ApuradoCofins) AS ApuradoCofins" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT " + Chr(13)
    SQL = SQL + "       Empresa, " + Chr(13)
    SQL = SQL + "       Sum(VlTotContNcper) AS TotalDebPis," + Chr(13)
    SQL = SQL + "       Sum(DECODE(VlTotCredDesc,0,VLCredor,VlTotCredDesc)) AS TotalCredPis," + Chr(13)
    SQL = SQL + "       Sum(VlTotContRec) AS ApuradoPis," + Chr(13)
    SQL = SQL + "       0 AS TotalDebCofins," + Chr(13)
    SQL = SQL + "       0 AS TotalCredCofins," + Chr(13)
    SQL = SQL + "       0 AS ApuradoCofins" + Chr(13)
    SQL = SQL + "       FROM LivSpedPisCofinsM200" + Chr(13)
    SQL = SQL + "       WHERE Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFim) + Chr(13)
    SQL = SQL + "       AND   " + Empresas + Chr(13)
    SQL = SQL + "       GROUP BY Empresa" + Chr(13)
    SQL = SQL + "       UNION " + Chr(13)
    SQL = SQL + "       SELECT " + Chr(13)
    SQL = SQL + "       Empresa, " + Chr(13)
    SQL = SQL + "       0 AS TotalDebPis," + Chr(13)
    SQL = SQL + "       0 AS TotalCredPis," + Chr(13)
    SQL = SQL + "       0 AS ApuradoPis," + Chr(13)
    SQL = SQL + "       Sum(VlTotContNcper) AS TotalDebCofins," + Chr(13)
    SQL = SQL + "       Sum(DECODE(VlTotCredDesc,0,VLCredor,VlTotCredDesc)) AS TotalCredCofins," + Chr(13)
    SQL = SQL + "       Sum(VlTotContRec) AS ApuradoCofins" + Chr(13)
    SQL = SQL + "       FROM LivSpedPisCofinsM600" + Chr(13)
    SQL = SQL + "       WHERE Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFim) + Chr(13)
    SQL = SQL + "       AND   " + Empresas + Chr(13)
    SQL = SQL + "       GROUP BY Empresa" + Chr(13)
    SQL = SQL + "      ) A" + Chr(13)
    SQL = SQL + " GROUP BY Empresa" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Me.Caption = "Totalizando Cst": DoEvents
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivSpedPisCofinsCstRel"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivSpedPisCofinsCstRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa                 VARCHAR2(2)  ," + Chr(13)
    SQL = SQL + " Cst                     VARCHAR2(2)  ," + Chr(13)
    SQL = SQL + " DC                      VARCHAR2(1)  ," + Chr(13)
    SQL = SQL + " ApuradoPis              NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " BasePis                 NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " Pis                     NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " Cofins                  NUMBER(16,4) )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " INSERT INTO  " + "T" + UsuarioCodigo + "_LivSpedPisCofinsCstRel" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Empresa AS Empresa," + Chr(13)
    SQL = SQL + " CstPis AS Cst," + Chr(13)
    SQL = SQL + " CASE WHEN CstPis <'50' THEN " + Chr(13)
    SQL = SQL + "     'D'" + Chr(13)
    SQL = SQL + " ELSE" + Chr(13)
    SQL = SQL + "     'C'" + Chr(13)
    SQL = SQL + " END AS DC," + Chr(13)
    SQL = SQL + " Sum(Total) AS Total," + Chr(13)
    SQL = SQL + " Sum(BasePis) AS BasePis," + Chr(13)
    SQL = SQL + " Sum(Pis) AS Pis," + Chr(13)
    SQL = SQL + " Sum(Cofins) AS Cofins" + Chr(13)
    SQL = SQL + " FROM  " + TabLivSpedPisCofinsApur + "" + Chr(13)
    SQL = SQL + " WHERE " + Empresas + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFim) + Chr(13)
    SQL = SQL + " GROUP BY Empresa," + Chr(13)
    SQL = SQL + "          CstPis"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Me.Caption = "Totalizando NatRec": DoEvents
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivSpedPisCofinsNatRecRel"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivSpedPisCofinsNatRecRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa                 VARCHAR2(2)  ," + Chr(13)
    SQL = SQL + " NatRec                  VARCHAR2(3)  ," + Chr(13)
    SQL = SQL + " DC                      VARCHAR2(1)  ," + Chr(13)
    SQL = SQL + " Total                   NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " BasePis                 NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " Pis                     NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " Cofins                  NUMBER(16,4) )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " INSERT INTO  " + "T" + UsuarioCodigo + "_LivSpedPisCofinsNatRecRel" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " NatRec," + Chr(13)
    SQL = SQL + " DC," + Chr(13)
    SQL = SQL + " Sum(Total) AS Total," + Chr(13)
    SQL = SQL + " Sum(BasePis) AS BasePis," + Chr(13)
    SQL = SQL + " Sum(Pis) AS Pis," + Chr(13)
    SQL = SQL + " Sum(Cofins) AS Cofins" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT " + Chr(13)
    SQL = SQL + "       Empresa AS Empresa," + Chr(13)
    SQL = SQL + "       NVL(NatRec,'000') AS NatRec," + Chr(13)
    SQL = SQL + "       CASE WHEN CstPis <'50' THEN " + Chr(13)
    SQL = SQL + "           'D'" + Chr(13)
    SQL = SQL + "       ELSE" + Chr(13)
    SQL = SQL + "           'C'" + Chr(13)
    SQL = SQL + "       END AS DC," + Chr(13)
    SQL = SQL + "       Sum(Total) AS Total," + Chr(13)
    SQL = SQL + "       Sum(BasePis) AS BasePis," + Chr(13)
    SQL = SQL + "       Sum(Pis) AS Pis," + Chr(13)
    SQL = SQL + "       Sum(Cofins) AS Cofins" + Chr(13)
    SQL = SQL + "       FROM  " + TabLivSpedPisCofinsApur + "" + Chr(13)
    SQL = SQL + "       WHERE " + Empresas + Chr(13)
    SQL = SQL + "       AND   Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFim) + Chr(13)
    SQL = SQL + "       GROUP BY Empresa," + Chr(13)
    SQL = SQL + "                 NatRec," + Chr(13)
    SQL = SQL + "                 CstPis" + Chr(13)
    SQL = SQL + "      ) A" + Chr(13)
    SQL = SQL + " GROUP BY Empresa," + Chr(13)
    SQL = SQL + " NatRec," + Chr(13)
    SQL = SQL + " DC"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Me.Caption = "Totalizando BaseCred": DoEvents
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivSpedPisCofinsBCredRel"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivSpedPisCofinsBCredRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa                 VARCHAR2(2)  ," + Chr(13)
    SQL = SQL + " BaseCred                VARCHAR2(2)  ," + Chr(13)
    SQL = SQL + " DC                      VARCHAR2(1)  ," + Chr(13)
    SQL = SQL + " Total                   NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " BasePis                 NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " Pis                     NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " Cofins                  NUMBER(16,4) )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " INSERT INTO  " + "T" + UsuarioCodigo + "_LivSpedPisCofinsBCredRel" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " BaseCred," + Chr(13)
    SQL = SQL + " DC," + Chr(13)
    SQL = SQL + " Sum(Total) AS Total," + Chr(13)
    SQL = SQL + " Sum(BasePis) AS BasePis," + Chr(13)
    SQL = SQL + " Sum(Pis) AS Pis," + Chr(13)
    SQL = SQL + " Sum(Cofins) AS Cofins" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT " + Chr(13)
    SQL = SQL + "       Empresa AS Empresa," + Chr(13)
    SQL = SQL + "       BaseCred AS BaseCred," + Chr(13)
    SQL = SQL + "       CASE WHEN CstPis <'50' THEN " + Chr(13)
    SQL = SQL + "           'D'" + Chr(13)
    SQL = SQL + "       ELSE" + Chr(13)
    SQL = SQL + "           'C'" + Chr(13)
    SQL = SQL + "       END AS DC," + Chr(13)
    SQL = SQL + "       Sum(Total) AS Total," + Chr(13)
    SQL = SQL + "       Sum(BasePis) AS BasePis," + Chr(13)
    SQL = SQL + "       Sum(Pis) AS Pis," + Chr(13)
    SQL = SQL + "       Sum(Cofins) AS Cofins" + Chr(13)
    SQL = SQL + "       FROM  " + TabLivSpedPisCofinsApur + "" + Chr(13)
    SQL = SQL + "       WHERE " + Empresas + Chr(13)
    SQL = SQL + "       AND   Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFim) + Chr(13)
    SQL = SQL + "       GROUP BY Empresa," + Chr(13)
    SQL = SQL + "                 BaseCred," + Chr(13)
    SQL = SQL + "                 CstPis" + Chr(13)
    SQL = SQL + "      ) A" + Chr(13)
    SQL = SQL + " GROUP BY Empresa," + Chr(13)
    SQL = SQL + " BaseCred," + Chr(13)
    SQL = SQL + " DC"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Me.Caption = "Totalizando Origem": DoEvents
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivSpedPisCofinsOrigemRel"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivSpedPisCofinsOrigemRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa                 VARCHAR2(2)  ," + Chr(13)
    SQL = SQL + " Origem                  VARCHAR2(5)  ," + Chr(13)
    SQL = SQL + " DC                      VARCHAR2(1)  ," + Chr(13)
    SQL = SQL + " Total                   NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " BasePis                 NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " Pis                     NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " Cofins                  NUMBER(16,4) )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " INSERT INTO  " + "T" + UsuarioCodigo + "_LivSpedPisCofinsOrigemRel" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " Origem," + Chr(13)
    SQL = SQL + " DC," + Chr(13)
    SQL = SQL + " Sum(Total) AS Total," + Chr(13)
    SQL = SQL + " Sum(BasePis) AS BasePis," + Chr(13)
    SQL = SQL + " Sum(Pis) AS Pis," + Chr(13)
    SQL = SQL + " Sum(Cofins) AS Cofins" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT " + Chr(13)
    SQL = SQL + "       Empresa AS Empresa," + Chr(13)
    SQL = SQL + "       Origem AS Origem," + Chr(13)
    SQL = SQL + "       CASE WHEN CstPis <'50' THEN " + Chr(13)
    SQL = SQL + "           'D'" + Chr(13)
    SQL = SQL + "       ELSE" + Chr(13)
    SQL = SQL + "           'C'" + Chr(13)
    SQL = SQL + "       END AS DC," + Chr(13)
    SQL = SQL + "       Sum(Total) AS Total," + Chr(13)
    SQL = SQL + "       Sum(BasePis) AS BasePis," + Chr(13)
    SQL = SQL + "       Sum(Pis) AS Pis," + Chr(13)
    SQL = SQL + "       Sum(Cofins) AS Cofins" + Chr(13)
    SQL = SQL + "       FROM  " + TabLivSpedPisCofinsApur + "" + Chr(13)
    SQL = SQL + "       WHERE " + Empresas + Chr(13)
    SQL = SQL + "       AND   Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFim) + Chr(13)
    SQL = SQL + "       GROUP BY Empresa," + Chr(13)
    SQL = SQL + "                 Origem," + Chr(13)
    SQL = SQL + "                 CstPis" + Chr(13)
    SQL = SQL + "      ) A" + Chr(13)
    SQL = SQL + " GROUP BY Empresa," + Chr(13)
    SQL = SQL + " Origem," + Chr(13)
    SQL = SQL + " DC"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Me.Caption = "Totalizando CodCred": DoEvents
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivSpedPisCofinsCdCredRel"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivSpedPisCofinsCdCredRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa                 VARCHAR2(2)  ," + Chr(13)
    SQL = SQL + " CodCred                 VARCHAR2(3)  ," + Chr(13)
    SQL = SQL + " NatbcCred               VARCHAR2(10) ," + Chr(13)
    SQL = SQL + " Cst                     VARCHAR2(2)  ," + Chr(13)
    SQL = SQL + " BasePis                 NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " BaseCofins              NUMBER(16,4) )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " INSERT INTO  " + "T" + UsuarioCodigo + "_LivSpedPisCofinsCdCredRel" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Empresa, " + Chr(13)
    SQL = SQL + " CodCred, " + Chr(13)
    SQL = SQL + " NatbcCred, " + Chr(13)
    SQL = SQL + " Cst," + Chr(13)
    SQL = SQL + " Sum(BasePis) AS BasePis," + Chr(13)
    SQL = SQL + " Sum(BaseCofins) AS BaseCofins" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT M.Empresa, M.CodCred, I.NatbcCred, I.CstPis AS Cst, SUM(I.VlBcPis) AS BasePis,0 AS BaseCofins " + Chr(13)
    SQL = SQL + "       FROM LivSpedPisCofinsM100 M, LivSpedPisCofinsM105 I" + Chr(13)
    SQL = SQL + "       WHERE M.Registro = I.Registro" + Chr(13)
    SQL = SQL + "       AND   M.Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFim) + Chr(13)
    SQL = SQL + "       AND   M." + Empresas + Chr(13)
    SQL = SQL + "       GROUP BY M.Empresa, M.CodCred, I.NatbcCred, I.CstPis" + Chr(13)
    SQL = SQL + "       UNION" + Chr(13)
    SQL = SQL + "       SELECT M.Empresa, M.CodCred, I.NatbcCred, I.CstCofins AS Cst, 0 AS BasePis,SUM(I.VlBcCofins) AS BaseCofins " + Chr(13)
    SQL = SQL + "       FROM LivSpedPisCofinsM500 M, LivSpedPisCofinsM505 I" + Chr(13)
    SQL = SQL + "       WHERE M.Registro = I.Registro" + Chr(13)
    SQL = SQL + "       AND   M.Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFim) + Chr(13)
    SQL = SQL + "       AND   M." + Empresas + Chr(13)
    SQL = SQL + "       GROUP BY M.Empresa, M.CodCred, I.NatbcCred, I.CstCofins" + Chr(13)
    SQL = SQL + "      ) A" + Chr(13)
    SQL = SQL + " GROUP BY" + Chr(13)
    SQL = SQL + " Empresa, " + Chr(13)
    SQL = SQL + " CodCred, " + Chr(13)
    SQL = SQL + " NatbcCred, " + Chr(13)
    SQL = SQL + " Cst" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Me.Caption = "Totalizando Cfop x Cst": DoEvents
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivSpedPisCofinsCfoCstRel"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivSpedPisCofinsCfoCstRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa                 VARCHAR2(2)  ," + Chr(13)
    SQL = SQL + " EntSai                  VARCHAR2(3)  ," + Chr(13)
    SQL = SQL + " Cfop                    VARCHAR2(4) ," + Chr(13)
    SQL = SQL + " Cst                     VARCHAR2(2)  ," + Chr(13)
    SQL = SQL + " ValorTotal              NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " BaseCalculo             NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " ValorPis                NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " ValorCofins             NUMBER(16,4) )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " INSERT INTO  " + "T" + UsuarioCodigo + "_LivSpedPisCofinsCfoCstRel" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Empresa AS Empresa," + Chr(13)
    SQL = SQL + " EntSai," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " Cst," + Chr(13)
    SQL = SQL + " SUM (ValorTotal) AS ValorTotal," + Chr(13)
    SQL = SQL + " SUM (BaseCalculo) AS BaseCalculo," + Chr(13)
    SQL = SQL + " SUM (ValorPis) AS ValorPis," + Chr(13)
    SQL = SQL + " SUM (ValorCofins) AS ValorCofins" + Chr(13)
    SQL = SQL + " FROM   (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       Empresa AS Empresa," + Chr(13)
    SQL = SQL + "       CASE WHEN Cfop BETWEEN '5000' AND   '7999'" + Chr(13)
    SQL = SQL + "           THEN 'Sai'" + Chr(13)
    SQL = SQL + "           ELSE 'Ent'" + Chr(13)
    SQL = SQL + "       END AS EntSai," + Chr(13)
    SQL = SQL + "       Cfop," + Chr(13)
    SQL = SQL + "       CstPis AS Cst," + Chr(13)
    SQL = SQL + "       Total AS ValorTotal," + Chr(13)
    SQL = SQL + "       BasePis AS BaseCalculo," + Chr(13)
    SQL = SQL + "       Pis AS ValorPis," + Chr(13)
    SQL = SQL + "       Cofins AS ValorCofins" + Chr(13)
    SQL = SQL + "       FROM  " + TabLivSpedPisCofinsApur + "" + Chr(13)
    SQL = SQL + "       WHERE " + Empresas + Chr(13)
    SQL = SQL + "       AND   Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFim) + Chr(13)
    SQL = SQL + " ) A" + Chr(13)
    SQL = SQL + " GROUP BY" + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " EntSai," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " Cst" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    Me.Caption = "Totalizando Cfop x Cst - Produto": DoEvents
    '*****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivSpedPisCofinsCfCsPrRel"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivSpedPisCofinsCfCsPrRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa                 VARCHAR2(2)  ," + Chr(13)
    SQL = SQL + " EntSai                  VARCHAR2(3)  ," + Chr(13)
    SQL = SQL + " Cfop                    VARCHAR2(4) ," + Chr(13)
    SQL = SQL + " Cst                     VARCHAR2(2)  ," + Chr(13)
    SQL = SQL + " Produto                 VARCHAR2(7)  ," + Chr(13)
    SQL = SQL + " ValorTotal              NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " BaseCalculo             NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " ValorPis                NUMBER(16,4) ," + Chr(13)
    SQL = SQL + " ValorCofins             NUMBER(16,4) )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " INSERT INTO  " + "T" + UsuarioCodigo + "_LivSpedPisCofinsCfCsPrRel" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Empresa AS Empresa," + Chr(13)
    SQL = SQL + " EntSai," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " Cst," + Chr(13)
    SQL = SQL + " Produto," + Chr(13)
    SQL = SQL + " SUM (ValorTotal) AS ValorTotal," + Chr(13)
    SQL = SQL + " SUM (BaseCalculo) AS BaseCalculo," + Chr(13)
    SQL = SQL + " SUM (ValorPis) AS ValorPis," + Chr(13)
    SQL = SQL + " SUM (ValorCofins) AS ValorCofins" + Chr(13)
    SQL = SQL + " FROM   (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       Empresa AS Empresa," + Chr(13)
    SQL = SQL + "       CASE WHEN Cfop BETWEEN '5000' AND   '7999'" + Chr(13)
    SQL = SQL + "           THEN 'Sai'" + Chr(13)
    SQL = SQL + "           ELSE 'Ent'" + Chr(13)
    SQL = SQL + "       END AS EntSai," + Chr(13)
    SQL = SQL + "       Cfop," + Chr(13)
    SQL = SQL + "       CstPis AS Cst," + Chr(13)
    SQL = SQL + "       Produto AS Produto," + Chr(13)
    SQL = SQL + "       Total AS ValorTotal," + Chr(13)
    SQL = SQL + "       BasePis AS BaseCalculo," + Chr(13)
    SQL = SQL + "       Pis AS ValorPis," + Chr(13)
    SQL = SQL + "       Cofins AS ValorCofins" + Chr(13)
    SQL = SQL + "       FROM  " + TabLivSpedPisCofinsApur + "" + Chr(13)
    SQL = SQL + "       WHERE " + Empresas + Chr(13)
    SQL = SQL + "       AND   Data BETWEEN " + MSqlDat(DataIni) + " AND " + MSqlDat(DataFim) + Chr(13)
    SQL = SQL + " ) A" + Chr(13)
    SQL = SQL + " GROUP BY" + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " EntSai," + Chr(13)
    SQL = SQL + " Cfop," + Chr(13)
    SQL = SQL + " Cst," + Chr(13)
    SQL = SQL + " Produto" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
500
    '*****************************************************************************************************************************
    If ChkRel(0).Value = 0 Then GoTo 1000
    '*****************************************************************************************************************************
    Me.Caption = "Gerando os Relatorio Apuração": DoEvents
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '*****************************************************************************************************************************
    Rpt = "LivSpedPisCofinsApuracaoRel.Rpt"
    '*****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '*****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivSpedPisCofinsApuracaoRel.rpt") Then
        '*************************************************************************************************************************
        Sql_LivSpedPisCofinsApuracaoRel
        '*************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '*****************************************************************************************************************************
    Imprimir.Action = 1
    '*****************************************************************************************************************************
1000
    '*****************************************************************************************************************************
    If ChkRel(1).Value = 0 Then GoTo 2000
    '*****************************************************************************************************************************
    Me.Caption = "Gerando os Relatorio NatRec": DoEvents
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '*****************************************************************************************************************************
    Rpt = "LivSpedPisCofinsNatRecRel.Rpt"
    '*****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '*****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivSpedPisCofinsNatRecRel.rpt") Then
        '*************************************************************************************************************************
        Sql_LivSpedPisCofinsNatRecRel
        '*************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '*****************************************************************************************************************************
    Imprimir.Action = 1
    '*****************************************************************************************************************************
2000
    '*****************************************************************************************************************************
    If ChkRel(2).Value = 0 Then GoTo 3000
    '*****************************************************************************************************************************
    Me.Caption = "Gerando os Relatorio Origem": DoEvents
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '*****************************************************************************************************************************
    Rpt = "LivSpedPisCofinsOrigemRel.Rpt"
    '*****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '*****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivSpedPisCofinsOrigemRel.rpt") Then
        '*************************************************************************************************************************
        Sql_LivSpedPisCofinsOrigemRel
        '*************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '*****************************************************************************************************************************
    Imprimir.Action = 1
    '*****************************************************************************************************************************
3000
    '*****************************************************************************************************************************
    If ChkRel(3).Value = 0 Then GoTo 4000
    '*****************************************************************************************************************************
    Me.Caption = "Gerando os Relatorio BaseCred": DoEvents
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '*****************************************************************************************************************************
    Rpt = "LivSpedPisCofinsBCredRel.Rpt"
    '*****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '*****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivSpedPisCofinsBCredRel.rpt") Then
    '*****************************************************************************************************************************
        Sql_LivSpedPisCofinsBCredRel
    '*****************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '*****************************************************************************************************************************
    Imprimir.Action = 1
    '*****************************************************************************************************************************
4000
    '*****************************************************************************************************************************
    If ChkRel(4).Value = 0 Then GoTo 5000
    '*****************************************************************************************************************************
    Me.Caption = "Gerando os Relatorio CodCred": DoEvents
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '*****************************************************************************************************************************
    Rpt = "LivSpedPisCofinsCdCredRel.Rpt"
    '*****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '*****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivSpedPisCofinsCdCredRel.rpt") Then
    '*****************************************************************************************************************************
    Sql_LivSpedPisCofinsCdCredRel
    '*****************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '*****************************************************************************************************************************
    Imprimir.Action = 1
    '*****************************************************************************************************************************
5000
    '*****************************************************************************************************************************
    If ChkRel(5).Value = 0 Then GoTo 6000
    '*****************************************************************************************************************************
    Me.Caption = "Gerando os Relatorio Cfop x Cst": DoEvents
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '*****************************************************************************************************************************
    Rpt = "LivSpedPisCofinsCfopCstRel.Rpt"
    '*****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '*****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivSpedPisCofinsCfopCstRel.rpt") Then
        '*************************************************************************************************************************
        Sql_LivSpedPisCofinsCfopCstRel
        '*************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '*****************************************************************************************************************************
    Imprimir.Action = 1
    '*****************************************************************************************************************************
6000
    '*****************************************************************************************************************************
    If ChkRel(6).Value = 0 Then GoTo 7000
    '*****************************************************************************************************************************
    Me.Caption = "Gerando os Relatorio Cfop x Cst - Produtos": DoEvents
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '*****************************************************************************************************************************
    Rpt = "LivSpedPisCofinsCfopCstPrRel.Rpt"
    '*****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '*****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '*****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivSpedPisCofinsCfopCstPrRel.rpt") Then
        '*************************************************************************************************************************
        Sql_LivSpedPisCofinsCfopCstPrRel
        '*************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '*****************************************************************************************************************************
    Imprimir.Action = 1
    '*****************************************************************************************************************************
7000
    '*****************************************************************************************************************************
    Me.Caption = Titulo
    '*****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivSpedPisCofinsApuracaoRel()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "         LivSpedPisCofinsApurRel.Empresa," + Chr(13)
    SQL = SQL + "         LivSpedPisCofinsApurRel.TotalDeBPis," + Chr(13)
    SQL = SQL + "         LivSpedPisCofinsApurRel.TotalCredPis," + Chr(13)
    SQL = SQL + "         LivSpedPisCofinsApurRel.ApuradoPis," + Chr(13)
    SQL = SQL + "         LivSpedPisCofinsApurRel.TotalDeBCofins," + Chr(13)
    SQL = SQL + "         LivSpedPisCofinsApurRel.TotalCredCofins," + Chr(13)
    SQL = SQL + "         LivSpedPisCofinsApurRel.ApuradoCofins," + Chr(13)
    SQL = SQL + "         WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "         CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "         CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "         CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "         CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "         CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "         CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "         CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "         CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "         CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "         CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivSpedPisCofinsApurRel LivSpedPisCofinsApurRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivSpedPisCofinsApurRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   LivSpedPisCofinsApurRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivSpedPisCofinsNatRecRel()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     LivSpedPisCofinsNatRecRel.NatRec," + Chr(13)
    SQL = SQL + "     LivSpedPisCofinsNatRecRel.DC," + Chr(13)
    SQL = SQL + "     LivSpedPisCofinsNatRecRel.Total," + Chr(13)
    SQL = SQL + "     LivSpedPisCofinsNatRecRel.BasePis," + Chr(13)
    SQL = SQL + "     LivSpedPisCofinsNatRecRel.Pis," + Chr(13)
    SQL = SQL + "     LivSpedPisCofinsNatRecRel.Cofins," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivSpedPisCofinsNatRecRel LivSpedPisCofinsNatRecRel," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivSpedPisCofinsNatRecRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   LivSpedPisCofinsNatRecRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivSpedPisCofinsOrigemRel()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "       LivSpedPisCofinsOrigemRel.Origem," + Chr(13)
    SQL = SQL + "       LivSpedPisCofinsOrigemRel.DC," + Chr(13)
    SQL = SQL + "       LivSpedPisCofinsOrigemRel.Total," + Chr(13)
    SQL = SQL + "       LivSpedPisCofinsOrigemRel.BasePis," + Chr(13)
    SQL = SQL + "       LivSpedPisCofinsOrigemRel.Pis," + Chr(13)
    SQL = SQL + "       LivSpedPisCofinsOrigemRel.Cofins," + Chr(13)
    SQL = SQL + "       WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "       CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "       CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "       CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "       CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "       CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "       CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "       CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "       CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "       CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "       CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivSpedPisCofinsOrigemRel LivSpedPisCofinsOrigemRel," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivSpedPisCofinsOrigemRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   LivSpedPisCofinsOrigemRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivSpedPisCofinsBCredRel()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     LivSpedPisCofinsBCredRel.BaseCred," + Chr(13)
    SQL = SQL + "     LivSpedPisCofinsBCredRel.DC," + Chr(13)
    SQL = SQL + "     LivSpedPisCofinsBCredRel.Total," + Chr(13)
    SQL = SQL + "     LivSpedPisCofinsBCredRel.BasePis," + Chr(13)
    SQL = SQL + "     LivSpedPisCofinsBCredRel.Pis," + Chr(13)
    SQL = SQL + "     LivSpedPisCofinsBCredRel.Cofins," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivSpedPisCofinsBCredRel LivSpedPisCofinsBCredRel," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + "     LivSpedPisCofinsBCredRel.Empresa = WorkEmpRel.Empresa AND" + Chr(13)
    SQL = SQL + "     LivSpedPisCofinsBCredRel.Empresa = CadEmpresa.Codigo AND" + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivSpedPisCofinsCdCredRel()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "         LivSpedPisCofinsCDCredRel.CodCred," + Chr(13)
    SQL = SQL + "         LivSpedPisCofinsCDCredRel.NatbcCred," + Chr(13)
    SQL = SQL + "         LivSpedPisCofinsCDCredRel.Cst," + Chr(13)
    SQL = SQL + "         LivSpedPisCofinsCDCredRel.BasePis," + Chr(13)
    SQL = SQL + "         CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "         CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "         CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "         CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "         CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "         CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "         CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "         CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "         WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "         CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "         CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivSpedPisCofinsCDCredRel LivSpedPisCofinsCDCredRel," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "     " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE LivSpedPisCofinsCDCredRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   LivSpedPisCofinsCDCredRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     LivSpedPisCofinsCDCredRel.CodCred ASC," + Chr(13)
    SQL = SQL + "     LivSpedPisCofinsCDCredRel.NatbcCred ASC," + Chr(13)
    SQL = SQL + "     LivSpedPisCofinsCDCredRel.Cst ASC" + Chr(13)
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivSpedPisCofinsCfopCstRel()
    If UsuarioBanco = "ORACLE" Then
        SQL = " SELECT" + Chr(13)
        SQL = SQL + "     LivSpedPisCofinsCfoCstRel.EntSai," + Chr(13)
        SQL = SQL + "     LivSpedPisCofinsCfoCstRel.Cfop," + Chr(13)
        SQL = SQL + "     LivSpedPisCofinsCfoCstRel.Cst," + Chr(13)
        SQL = SQL + "     LivSpedPisCofinsCfoCstRel.ValorTotal," + Chr(13)
        SQL = SQL + "     LivSpedPisCofinsCfoCstRel.BaseCalculo," + Chr(13)
        SQL = SQL + "     LivSpedPisCofinsCfoCstRel.ValorPis," + Chr(13)
        SQL = SQL + "     LivSpedPisCofinsCfoCstRel.ValorCofins," + Chr(13)
        SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
        SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
        SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
        SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
        SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
        SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
        SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
        SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
        SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
        SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
        SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
        SQL = SQL + " FROM" + Chr(13)
        SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivSpedPisCofinsCfoCstRel LivSpedPisCofinsCfoCstRel," + Chr(13)
        SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
        SQL = SQL + "     " + UsuarioOracle + ".CadEmpresa," + Chr(13)
        SQL = SQL + "     " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
        SQL = SQL + " WHERE LivSpedPisCofinsCfoCstRel.Empresa = CadEmpresa.Codigo" + Chr(13)
        SQL = SQL + " AND   LivSpedPisCofinsCfoCstRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
        SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
        SQL = SQL + " AND   LivSpedPisCofinsCfoCstRel.Cfop > = '5000'" + Chr(13)
        SQL = SQL + " ORDER BY" + Chr(13)
        SQL = SQL + "     LivSpedPisCofinsCfoCstRel.EntSai ASC," + Chr(13)
        SQL = SQL + "     LivSpedPisCofinsCfoCstRel.Cfop ASC," + Chr(13)
        SQL = SQL + "     LivSpedPisCofinsCfoCstRel.Cst ASC" + Chr(13)
    Else
        SQL = " SELECT                                                                                                                                                                                                " + Chr(13)
        SQL = SQL + "     LIVSPEDPISCOFINSCFOCSTREL.entsai,                                                                                                                                                           " + Chr(13)
        SQL = SQL + "     LIVSPEDPISCOFINSCFOCSTREL.cfop,                                                                                                                                                             " + Chr(13)
        SQL = SQL + "     LIVSPEDPISCOFINSCFOCSTREL.cst,                                                                                                                                                              " + Chr(13)
        SQL = SQL + "     LIVSPEDPISCOFINSCFOCSTREL.valortotal,                                                                                                                                                       " + Chr(13)
        SQL = SQL + "     LIVSPEDPISCOFINSCFOCSTREL.basecalculo,                                                                                                                                                      " + Chr(13)
        SQL = SQL + "     LIVSPEDPISCOFINSCFOCSTREL.valorpis,                                                                                                                                                         " + Chr(13)
        SQL = SQL + "     LIVSPEDPISCOFINSCFOCSTREL.valorcofins,                                                                                                                                                      " + Chr(13)
        SQL = SQL + "     CADEMPRESA.codigo,                                                                                                                                                                          " + Chr(13)
        SQL = SQL + "     CADEMPRESA.nome,                                                                                                                                                                            " + Chr(13)
        SQL = SQL + "     CADEMPRESA.endereco,                                                                                                                                                                        " + Chr(13)
        SQL = SQL + "     CADEMPRESA.cep,                                                                                                                                                                             " + Chr(13)
        SQL = SQL + "     CADEMPRESA.cnpj,                                                                                                                                                                            " + Chr(13)
        SQL = SQL + "     CADEMPRESA.ie,                                                                                                                                                                              " + Chr(13)
        SQL = SQL + "     CADEMPRESA.bairro,                                                                                                                                                                          " + Chr(13)
        SQL = SQL + "     CADEMPRESA.numero,                                                                                                                                                                          " + Chr(13)
        SQL = SQL + "     WORKEMPREL.data,                                                                                                                                                                            " + Chr(13)
        SQL = SQL + "     CEPEMPRESA.nome,                                                                                                                                                                            " + Chr(13)
        SQL = SQL + "     CEPEMPRESA.uf                                                                                                                                                                               " + Chr(13)
        SQL = SQL + " FROM                                                                                                                                                                                            " + Chr(13)
        SQL = SQL + "     { oj ((" + UsuarioOracle + ".T" + UsuarioCodigo + "_livspedpiscofinscfocstrel LIVSPEDPISCOFINSCFOCSTREL INNER JOIN " + UsuarioOracle + ".T" + UsuarioCodigo + "_workemprel WORKEMPREL ON    " + Chr(13)
        SQL = SQL + "         LIVSPEDPISCOFINSCFOCSTREL.empresa = WORKEMPREL.empresa)                                                                                                                                 " + Chr(13)
        SQL = SQL + "      INNER JOIN " + UsuarioOracle + ".cadempresa CADEMPRESA ON                                                                                                                                  " + Chr(13)
        SQL = SQL + "         LIVSPEDPISCOFINSCFOCSTREL.empresa = CADEMPRESA.codigo)                                                                                                                                  " + Chr(13)
        SQL = SQL + "      INNER JOIN " + UsuarioOracle + ".cep CEPEMPRESA ON                                                                                                                                         " + Chr(13)
        SQL = SQL + "         CADEMPRESA.cep = CEPEMPRESA.codigo}                                                                                                                                                     " + Chr(13)
        SQL = SQL + " ORDER BY                                                                                                                                                                                        " + Chr(13)
        SQL = SQL + "     LIVSPEDPISCOFINSCFOCSTREL.entsai ASC,                                                                                                                                                       " + Chr(13)
        SQL = SQL + "     LIVSPEDPISCOFINSCFOCSTREL.cfop ASC,                                                                                                                                                         " + Chr(13)
        SQL = SQL + "     LIVSPEDPISCOFINSCFOCSTREL.cst ASC                                                                                                                                                           " + Chr(13)
    End If
End Sub
'********************************************************************************************************************************
Private Sub Sql_LivSpedPisCofinsCfopCstPrRel()
    If UsuarioBanco = "ORACLE" Then
        SQL = " SELECT" + Chr(13)
        SQL = SQL + "   LivSpedPisCofinsCfoCstPRRel.EntSai," + Chr(13)
        SQL = SQL + "   LivSpedPisCofinsCfoCstPRRel.Cfop," + Chr(13)
        SQL = SQL + "   LivSpedPisCofinsCfoCstPRRel.Cst," + Chr(13)
        SQL = SQL + "   LivSpedPisCofinsCfoCstPRRel.Produto," + Chr(13)
        SQL = SQL + "   LivSpedPisCofinsCfoCstPRRel.ValorTotal," + Chr(13)
        SQL = SQL + "   LivSpedPisCofinsCfoCstPRRel.BaseCalculo," + Chr(13)
        SQL = SQL + "   LivSpedPisCofinsCfoCstPRRel.ValorPis," + Chr(13)
        SQL = SQL + "   LivSpedPisCofinsCfoCstPRRel.ValorCofins," + Chr(13)
        SQL = SQL + "   CadEmpresa.Codigo," + Chr(13)
        SQL = SQL + "   CadEmpresa.Nome," + Chr(13)
        SQL = SQL + "   CadEmpresa.Endereco," + Chr(13)
        SQL = SQL + "   CadEmpresa.Cep," + Chr(13)
        SQL = SQL + "   CadEmpresa.Cnpj," + Chr(13)
        SQL = SQL + "   CadEmpresa.Ie," + Chr(13)
        SQL = SQL + "   CadEmpresa.Bairro," + Chr(13)
        SQL = SQL + "   CadEmpresa.Numero," + Chr(13)
        SQL = SQL + "   WorkEmpRel.Data," + Chr(13)
        SQL = SQL + "   CadProduto.Nome," + Chr(13)
        SQL = SQL + "   CepEmpresa.Nome," + Chr(13)
        SQL = SQL + "   CepEmpresa.Uf" + Chr(13)
        SQL = SQL + " FROM" + Chr(13)
        SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_LivSpedPisCofinsCfcsprRel LivSpedPisCofinsCfoCstPRRel," + Chr(13)
        SQL = SQL + "     " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
        SQL = SQL + "     " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
        SQL = SQL + "     " + UsuarioOracle + ".Cep CepEmpresa," + Chr(13)
        SQL = SQL + "     " + UsuarioOracle + ".CadProduto CadProduto" + Chr(13)
        SQL = SQL + " WHERE LivSpedPisCofinsCfoCstPRRel.Empresa = CadEmpresa.Codigo" + Chr(13)
        SQL = SQL + " AND   LivSpedPisCofinsCfoCstPRRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
        SQL = SQL + " AND   LivSpedPisCofinsCfoCstPRRel.Produto = CadProduto.Referencia" + Chr(13)
        SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
        SQL = SQL + " AND   LivSpedPisCofinsCfoCstPRRel.Cfop > = '5000'" + Chr(13)
        SQL = SQL + " ORDER BY" + Chr(13)
        SQL = SQL + "     LivSpedPisCofinsCfoCstPRRel.EntSai ASC," + Chr(13)
        SQL = SQL + "     LivSpedPisCofinsCfoCstPRRel.Cfop ASC," + Chr(13)
        SQL = SQL + "     LivSpedPisCofinsCfoCstPRRel.Cst ASC" + Chr(13)
    Else
        SQL = " SELECT                                                                                                                                                                                                    " + Chr(13)
        SQL = SQL + " LIVSPEDPISCOFINSCFOCSTPRREL.entsai,                                                                                                                                                                 " + Chr(13)
        SQL = SQL + " LIVSPEDPISCOFINSCFOCSTPRREL.cfop,                                                                                                                                                                   " + Chr(13)
        SQL = SQL + " LIVSPEDPISCOFINSCFOCSTPRREL.cst,                                                                                                                                                                    " + Chr(13)
        SQL = SQL + " LIVSPEDPISCOFINSCFOCSTPRREL.produto,                                                                                                                                                                " + Chr(13)
        SQL = SQL + " LIVSPEDPISCOFINSCFOCSTPRREL.valortotal,                                                                                                                                                             " + Chr(13)
        SQL = SQL + " LIVSPEDPISCOFINSCFOCSTPRREL.basecalculo,                                                                                                                                                            " + Chr(13)
        SQL = SQL + " LIVSPEDPISCOFINSCFOCSTPRREL.valorpis,                                                                                                                                                               " + Chr(13)
        SQL = SQL + " LIVSPEDPISCOFINSCFOCSTPRREL.valorcofins,                                                                                                                                                            " + Chr(13)
        SQL = SQL + " CADEMPRESA.codigo,                                                                                                                                                                                  " + Chr(13)
        SQL = SQL + " CADEMPRESA.nome,                                                                                                                                                                                    " + Chr(13)
        SQL = SQL + " CADEMPRESA.endereco,                                                                                                                                                                                " + Chr(13)
        SQL = SQL + " CADEMPRESA.cep,                                                                                                                                                                                     " + Chr(13)
        SQL = SQL + " CADEMPRESA.cnpj,                                                                                                                                                                                    " + Chr(13)
        SQL = SQL + " CADEMPRESA.ie,                                                                                                                                                                                      " + Chr(13)
        SQL = SQL + " CADEMPRESA.bairro,                                                                                                                                                                                  " + Chr(13)
        SQL = SQL + " CADEMPRESA.numero,                                                                                                                                                                                  " + Chr(13)
        SQL = SQL + " WORKEMPREL.data,                                                                                                                                                                                    " + Chr(13)
        SQL = SQL + " CADPRODUTO.nome,                                                                                                                                                                                    " + Chr(13)
        SQL = SQL + " CEPEMPRESA.nome,                                                                                                                                                                                    " + Chr(13)
        SQL = SQL + " CEPEMPRESA.uf                                                                                                                                                                                       " + Chr(13)
        SQL = SQL + " FROM                                                                                                                                                                                                " + Chr(13)
        SQL = SQL + "     { oj (((" + UsuarioOracle + ".T" + UsuarioCodigo + "_livspedpiscofinscfcsprrel LIVSPEDPISCOFINSCFOCSTPRREL INNER JOIN " + UsuarioOracle + ".T" + UsuarioCodigo + "_workemprel WORKEMPREL ON     " + Chr(13)
        SQL = SQL + "         LIVSPEDPISCOFINSCFOCSTPRREL.empresa = WORKEMPREL.empresa)                                                                                                                                   " + Chr(13)
        SQL = SQL + "      INNER JOIN " + UsuarioOracle + ".cadproduto CADPRODUTO ON                                                                                                                                      " + Chr(13)
        SQL = SQL + "         LIVSPEDPISCOFINSCFOCSTPRREL.produto = CADPRODUTO.referencia)                                                                                                                                " + Chr(13)
        SQL = SQL + "      INNER JOIN " + UsuarioOracle + ".cadempresa CADEMPRESA ON                                                                                                                                      " + Chr(13)
        SQL = SQL + "         LIVSPEDPISCOFINSCFOCSTPRREL.empresa = CADEMPRESA.codigo)                                                                                                                                    " + Chr(13)
        SQL = SQL + "      INNER JOIN " + UsuarioOracle + ".cep CEPEMPRESA ON                                                                                                                                             " + Chr(13)
        SQL = SQL + "         CADEMPRESA.cep = CEPEMPRESA.codigo}                                                                                                                                                         " + Chr(13)
        SQL = SQL + " WHERE                                                                                                                                                                                               " + Chr(13)
        SQL = SQL + "     LIVSPEDPISCOFINSCFOCSTPRREL.cfop >= '500'                                                                                                                                                       " + Chr(13)
        SQL = SQL + " ORDER BY                                                                                                                                                                                            " + Chr(13)
        SQL = SQL + "     LIVSPEDPISCOFINSCFOCSTPRREL.entsai ASC,                                                                                                                                                         " + Chr(13)
        SQL = SQL + "     LIVSPEDPISCOFINSCFOCSTPRREL.cfop ASC,                                                                                                                                                           " + Chr(13)
        SQL = SQL + "     LIVSPEDPISCOFINSCFOCSTPRREL.cst ASC                                                                                                                                                             " + Chr(13)
    End If
End Sub
'********************************************************************************************************************************
Private Sub CmdCancel_Click()
    FrmLivSpedPisCofins.Show
    Unload Me
End Sub

