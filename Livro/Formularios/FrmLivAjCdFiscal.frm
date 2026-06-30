VERSION 5.00
Begin VB.Form FrmLivAjCdFiscal 
   Caption         =   "Ajuste dos Códigos Fiscais"
   ClientHeight    =   6420
   ClientLeft      =   60
   ClientTop       =   405
   ClientWidth     =   11280
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmLivAjCdFiscal.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6420
   ScaleWidth      =   11280
   Begin VB.Frame Frame1 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   6435
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11325
      Begin VB.CommandButton CmdImpCancel 
         Height          =   850
         Left            =   5610
         Picture         =   "FrmLivAjCdFiscal.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   5280
         Width           =   5000
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   850
         Left            =   540
         Picture         =   "FrmLivAjCdFiscal.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   5280
         Width           =   5000
      End
      Begin VB.Label LblProd 
         Alignment       =   2  'Center
         BackColor       =   &H000000FF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00C0FFFF&
         Height          =   460
         Left            =   525
         TabIndex        =   4
         Top             =   4470
         Visible         =   0   'False
         Width           =   10005
      End
      Begin VB.Label LblMns 
         Alignment       =   2  'Center
         Caption         =   "Atenção !!!"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3105
         Left            =   1170
         TabIndex        =   1
         Top             =   360
         Width           =   7395
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   1575
         Left            =   9000
         Picture         =   "FrmLivAjCdFiscal.frx":149E
         Stretch         =   -1  'True
         Top             =   600
         Width           =   1635
      End
   End
End
Attribute VB_Name = "FrmLivAjCdFiscal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Produto As String
'***********************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    '****************************************************************************************************************************
    Me.Height = 6885
    Me.Width = 11393
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 930
    '****************************************************************************************************************************
    Me.Show: DoEvents
    '****************************************************************************************************************************
    LblMns = "ATENÇÃO !!! " + Chr(13)
    LblMns = LblMns + " Esta rotina somente deverá ser passada quando so produtos do Superus sobrescrever os Produtos Fiscais do Linner" + Chr(13) + Chr(13)
    LblMns = LblMns + " SERÃO ATUALIZADOS OS" + Chr(13)
    LblMns = LblMns + " PRODUTOS FISCAIS ..." + Chr(13)
    
    '****************************************************************************************************************************
End Sub
Private Sub CmdImpOK_Click()
    '****************************************************************************************************************************
    Me.Hide
    Msg = MsgBox("Deseja reamente fazer o Ajuste ???", vbQuestion + vbYesNo, "Atenção!")
    Me.Show: DoEvents
    '****************************************************************************************************************************
    If Msg = vbNo Then Unload Me: Exit Sub
    '****************************************************************************************************************************
    CmdImpOk.Enabled = False
    CmdImpCancel.Enabled = False
    LblProd.Visible = True
    '****************************************************************************************************************************
    Produto = "30000-4": Incluir
   'Produto = "30001-2": Incluir
    Produto = "30002-0": Incluir
    Produto = "30003-9": Incluir
    Produto = "30004-7": Incluir
    Produto = "30005-5": Incluir
    Produto = "30006-3": Incluir
    Produto = "30007-1": Incluir
    Produto = "30008-0": Incluir
    Produto = "30009-8": Incluir
    Produto = "30010-1": Incluir
    Produto = "30011-0": Incluir
    Produto = "30012-8": Incluir
    Produto = "30013-6": Incluir
    Produto = "30014-4": Incluir
    Produto = "30015-2": Incluir
    Produto = "30016-0": Incluir
    Produto = "30017-9": Incluir
    Produto = "30018-7": Incluir
    Produto = "30019-0": Incluir
    Produto = "30019-5": Incluir
    Produto = "30020-9": Incluir
    Produto = "30021-7": Incluir
    Produto = "30022-5": Incluir
    Produto = "30023-3": Incluir
    Produto = "30024-1": Incluir
    Produto = "30025-0": Incluir
    Produto = "30026-8": Incluir
    Produto = "30027-6": Incluir
    Produto = "30028-4": Incluir
    Produto = "30029-9": Incluir
    Produto = "30030-6": Incluir
    Produto = "30031-4": Incluir
    Produto = "30032-2": Incluir
    Produto = "30033-0": Incluir
    Produto = "30034-9": Incluir
    Produto = "30035-7": Incluir
    Produto = "30036-5": Incluir
    Produto = "30037-3": Incluir
    Produto = "30038-1": Incluir
    Produto = "30039-0": Incluir
    Produto = "30040-3": Incluir
    Produto = "30041-1": Incluir
    Produto = "30042-0": Incluir
    Produto = "30043-8": Incluir
    Produto = "30044-6": Incluir
    Produto = "30045-4": Incluir
    Produto = "30046-2": Incluir
    Produto = "30047-0": Incluir
    Produto = "30048-9": Incluir
    Produto = "30049-7": Incluir
    Produto = "30050-0": Incluir
    Produto = "30051-9": Incluir
    Produto = "30052-7": Incluir
    Produto = "30053-5": Incluir
    Produto = "30054-3": Incluir
    Produto = "30055-1": Incluir
    Produto = "30056-0": Incluir
    Produto = "30057-8": Incluir
    Produto = "30058-6": Incluir
    Produto = "30059-4": Incluir
    Produto = "30060-8": Incluir
    Produto = "30061-6": Incluir
    Produto = "30062-4": Incluir
    Produto = "30063-2": Incluir
    Produto = "30064-0": Incluir
    Produto = "30065-9": Incluir
    Produto = "30066-7": Incluir
    Produto = "30067-5": Incluir
    Produto = "30068-3": Incluir
    Produto = "30069-1": Incluir
    Produto = "30070-5": Incluir
    Produto = "30071-3": Incluir
    Produto = "30072-1": Incluir
    Produto = "30073-0": Incluir
    Produto = "30074-8": Incluir
    Produto = "30075-6": Incluir
    SemCadastro
    Produto = "30000-4": Ajustar
    Produto = "30001-2": Ajustar
    Produto = "30002-0": Ajustar
    Produto = "30003-9": Ajustar
    Produto = "30004-7": Ajustar
    Produto = "30005-5": Ajustar
    Produto = "30006-3": Ajustar
    Produto = "30007-1": Ajustar
    Produto = "30008-0": Ajustar
    Produto = "30009-8": Ajustar
    Produto = "30010-1": Ajustar
    Produto = "30011-0": Ajustar
    Produto = "30012-8": Ajustar
    Produto = "30013-6": Ajustar
    Produto = "30014-4": Ajustar
    Produto = "30015-2": Ajustar
    Produto = "30016-0": Ajustar
    Produto = "30017-9": Ajustar
    Produto = "30018-7": Ajustar
    Produto = "30019-0": Ajustar
    Produto = "30019-5": Ajustar
    Produto = "30020-9": Ajustar
    Produto = "30021-7": Ajustar
    Produto = "30022-5": Ajustar
    Produto = "30023-3": Ajustar
    Produto = "30024-1": Ajustar
    Produto = "30025-0": Ajustar
    Produto = "30026-8": Ajustar
    Produto = "30027-6": Ajustar
    Produto = "30028-4": Ajustar
    Produto = "30029-9": Ajustar
    Produto = "30030-6": Ajustar
    Produto = "30031-4": Ajustar
    Produto = "30032-2": Ajustar
    Produto = "30033-0": Ajustar
    Produto = "30034-9": Ajustar
    Produto = "30035-7": Ajustar
    Produto = "30036-5": Ajustar
    Produto = "30037-3": Ajustar
    Produto = "30038-1": Ajustar
    Produto = "30039-0": Ajustar
    Produto = "30040-3": Ajustar
    Produto = "30041-1": Ajustar
    Produto = "30042-0": Ajustar
    Produto = "30043-8": Ajustar
    Produto = "30044-6": Ajustar
    Produto = "30045-4": Ajustar
    Produto = "30046-2": Ajustar
    Produto = "30047-0": Ajustar
    Produto = "30048-9": Ajustar
    Produto = "30049-7": Ajustar
    Produto = "30050-0": Ajustar
    Produto = "30051-9": Ajustar
    Produto = "30052-7": Ajustar
    Produto = "30053-5": Ajustar
    Produto = "30054-3": Ajustar
    Produto = "30055-1": Ajustar
    Produto = "30056-0": Ajustar
    Produto = "30057-8": Ajustar
    Produto = "30058-6": Ajustar
    Produto = "30059-4": Ajustar
    Produto = "30060-8": Ajustar
    Produto = "30061-6": Ajustar
    Produto = "30062-4": Ajustar
    Produto = "30063-2": Ajustar
    Produto = "30064-0": Ajustar
    Produto = "30065-9": Ajustar
    Produto = "30066-7": Ajustar
    Produto = "30067-5": Ajustar
    Produto = "30068-3": Ajustar
    Produto = "30069-1": Ajustar
    Produto = "30070-5": Ajustar
    Produto = "30071-3": Ajustar
    Produto = "30072-1": Ajustar
    Produto = "30073-0": Ajustar
    Produto = "30074-8": Ajustar
    Produto = "30075-6": Ajustar
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LblProd = "AGUARDE !!! AJUSTES FINAIS ...": DoEvents
    '****************************************************************************************************************************
    SQL = " UPDATE CadProduto SET SintegraIcm = 0 WHERE Codigo = '30000-4'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 18 WHERE Codigo = '30001-2'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 7 WHERE Codigo = '30002-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 12 WHERE Codigo = '30003-9'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 25 WHERE Codigo = '30004-7'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 0 WHERE Codigo = '30005-5'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 2.16 WHERE Codigo = '30006-3'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 3.1 WHERE Codigo = '30007-1'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 8.4 WHERE Codigo = '30008-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 0 WHERE Codigo = '30009-8'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 0 WHERE Codigo = '30010-1'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 8 WHERE Codigo = '30011-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 13 WHERE Codigo = '30012-8'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 19 WHERE Codigo = '30013-6'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 26 WHERE Codigo = '30014-4'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 3 WHERE Codigo = '30015-2'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 9 WHERE Codigo = '30016-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 17 WHERE Codigo = '30017-9'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 27 WHERE Codigo = '30018-7'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 11 WHERE Codigo = '30019-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 11.9 WHERE Codigo = '30019-5'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 12.71 WHERE Codigo = '30020-9'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 7.41 WHERE Codigo = '30021-7'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 29 WHERE Codigo = '30022-5'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 35 WHERE Codigo = '30023-3'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 21 WHERE Codigo = '30024-1'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 20 WHERE Codigo = '30025-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 5.6 WHERE Codigo = '30026-8'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 14 WHERE Codigo = '30027-6'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 38 WHERE Codigo = '30028-4'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 18.9 WHERE Codigo = '30029-9'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 3.6 WHERE Codigo = '30030-6'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 3.2 WHERE Codigo = '30031-4'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 37 WHERE Codigo = '30032-2'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 23 WHERE Codigo = '30033-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 0 WHERE Codigo = '30034-9'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 4.5 WHERE Codigo = '30035-7'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 17.5 WHERE Codigo = '30036-5'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 41 WHERE Codigo = '30037-3'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 5 WHERE Codigo = '30038-1'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 8.8 WHERE Codigo = '30039-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 4 WHERE Codigo = '30040-3'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 39 WHERE Codigo = '30041-1'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 10.8 WHERE Codigo = '30042-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 10 WHERE Codigo = '30043-8'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 12.6 WHERE Codigo = '30044-6'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 4.14 WHERE Codigo = '30045-4'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 4.7 WHERE Codigo = '30046-2'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 9.4 WHERE Codigo = '30047-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 13.3 WHERE Codigo = '30048-9'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 19.5 WHERE Codigo = '30049-7'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 5.5 WHERE Codigo = '30050-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 4.2 WHERE Codigo = '30051-9'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 11.2 WHERE Codigo = '30052-7'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 3.69 WHERE Codigo = '30053-5'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 9.14 WHERE Codigo = '30054-3'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 0.95 WHERE Codigo = '30055-1'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 2.72 WHERE Codigo = '30056-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 3.68 WHERE Codigo = '30057-8'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 10.50 WHERE Codigo = '30058-6'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 3.74 WHERE Codigo = '30059-4'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 3.87 WHERE Codigo = '30060-8'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 2.62 WHERE Codigo = '30061-6'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 4.01 WHERE Codigo = '30062-4'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 2.00 WHERE Codigo = '30063-2'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 4.40 WHERE Codigo = '30064-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 31.00 WHERE Codigo = '30065-9'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 30.76 WHERE Codigo = '30066-7'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 13.33 WHERE Codigo = '30067-5'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 25.62 WHERE Codigo = '30068-3'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 11.70 WHERE Codigo = '30069-1'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 1.43 WHERE Codigo = '30070-5'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 30 WHERE Codigo = '30071-3'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 4.51 WHERE Codigo = '30072-1'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 3.98 WHERE Codigo = '30073-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 20.5 WHERE Codigo = '30074-8'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET SintegraIcm = 15 WHERE Codigo = '30075-6'": AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30000-4'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30001-2'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30002-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30003-9'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30004-7'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30005-5'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30006-3'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30007-1'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30008-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30009-8'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30010-1'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30011-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30012-8'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30013-6'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30014-4'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30015-2'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30016-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30017-9'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30018-7'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30019-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30019-5'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30020-9'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30021-7'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30022-5'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30023-3'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30024-1'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30025-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30026-8'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30027-6'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30028-4'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30029-9'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30030-6'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30031-4'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30032-2'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30033-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30034-9'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30035-7'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30036-5'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30037-3'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30038-1'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30039-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30040-3'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30041-1'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30042-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30043-8'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30044-6'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30045-4'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30046-2'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30047-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30048-9'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30049-7'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30050-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30051-9'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30052-7'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30053-5'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30054-3'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30055-1'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30056-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30057-8'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30058-6'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30059-4'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30060-8'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30061-6'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30062-4'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30063-2'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30064-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30065-9'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30066-7'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30067-5'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30068-3'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30069-1'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30070-5'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30071-3'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30072-1'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30073-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30074-8'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Referencia = NULL WHERE Codigo = '30075-6'": AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE CadProduto SET" + Chr(13)
    SQL = SQL + "Referencia = 'FISCAL'||SUBSTR(Codigo,1,5)||SUBSTR(Codigo,7,1)" + Chr(13)
    SQL = SQL + "WHERE Referencia IS NULL" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.IS' WHERE Codigo = '30000-4'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.18.00%' WHERE Codigo = '30001-2'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.7.00%' WHERE Codigo = '30002-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.12.00%' WHERE Codigo = '30003-9'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.25.00%' WHERE Codigo = '30004-7'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.ST' WHERE Codigo = '30005-5'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.2.160%' WHERE Codigo = '30006-3'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.3.10%' WHERE Codigo = '30007-1'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.8.40%' WHERE Codigo = '30008-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.0.00%' WHERE Codigo = '30009-8'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.0.00%' WHERE Codigo = '30010-1'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.8.00%' WHERE Codigo = '30011-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.13.00%' WHERE Codigo = '30012-8'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.19.00%' WHERE Codigo = '30013-6'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.26.00%' WHERE Codigo = '30014-4'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.3.00%' WHERE Codigo = '30015-2'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.9.00%' WHERE Codigo = '30016-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.17.00%' WHERE Codigo = '30017-9'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.27.00%' WHERE Codigo = '30018-7'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.11.00%' WHERE Codigo = '30019-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.11.90%' WHERE Codigo = '30019-5'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.12.71%' WHERE Codigo = '30020-9'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.7.41%' WHERE Codigo = '30021-7'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.29.00%' WHERE Codigo = '30022-5'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.35.00%' WHERE Codigo = '30023-3'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.21.00%' WHERE Codigo = '30024-1'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.20.00%' WHERE Codigo = '30025-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.5.60%' WHERE Codigo = '30026-8'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.14.00%' WHERE Codigo = '30027-6'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.38.00%' WHERE Codigo = '30028-4'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.18.90%' WHERE Codigo = '30029-9'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.3.60%' WHERE Codigo = '30030-6'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.3.20%' WHERE Codigo = '30031-4'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.37.00%' WHERE Codigo = '30032-2'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.23.00%' WHERE Codigo = '30033-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.0.00%' WHERE Codigo = '30034-9'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.4.50%' WHERE Codigo = '30035-7'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.17.50%' WHERE Codigo = '30036-5'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.41.00%' WHERE Codigo = '30037-3'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.5.00%' WHERE Codigo = '30038-1'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.8.80%' WHERE Codigo = '30039-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.4.00%' WHERE Codigo = '30040-3'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.39.00%' WHERE Codigo = '30041-1'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.10.80%' WHERE Codigo = '30042-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.10.00%' WHERE Codigo = '30043-8'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.12.60%' WHERE Codigo = '30044-6'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.4.14%' WHERE Codigo = '30045-4'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.4.70%' WHERE Codigo = '30046-2'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.9.40%' WHERE Codigo = '30047-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.13.30%' WHERE Codigo = '30048-9'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.19.50%' WHERE Codigo = '30049-7'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.5.50%'  WHERE Codigo = '30050-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.4.20%' WHERE Codigo = '30051-9'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.11.20%' WHERE Codigo = '30052-7'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.3.69%' WHERE Codigo = '30053-5'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.9.14%' WHERE Codigo = '30054-3'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.0.95%' WHERE Codigo = '30055-1'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.2.72%' WHERE Codigo = '30056-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.3.68%' WHERE Codigo = '30057-8'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.10.50%' WHERE Codigo = '30058-6'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.3.74%' WHERE Codigo = '30059-4'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.3.87%' WHERE Codigo = '30060-8'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.2.62%' WHERE Codigo = '30061-6'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.4.01%' WHERE Codigo = '30062-4'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.2.00%' WHERE Codigo = '30063-2'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.4.40%' WHERE Codigo = '30064-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.31.00%' WHERE Codigo = '30065-9'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.30.76%' WHERE Codigo = '30066-7'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.13.33%' WHERE Codigo = '30067-5'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.25.62%' WHERE Codigo = '30068-3'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.11.70%' WHERE Codigo = '30069-1'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.1.43%' WHERE Codigo = '30070-5'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.30.00%' WHERE Codigo = '30071-3'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.4.51%' WHERE Codigo = '30072-1'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CadProduto SET Nome = 'PRODUTOS TRIB.3.98%' WHERE Codigo = '30073-0'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CADPRODUTO SET NOME = 'PRODUTOS TRIB.20.50%' WHERE CODIGO = '30074-8'": AbreTabela.SqlSELECT (SQL)
    SQL = " UPDATE CADPRODUTO SET NOME = 'PRODUTOS TRIB.15.00%' WHERE CODIGO = '30075-6'": AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE CadProduto SET NomeComplementar = Nome,NomeReduzido = SUBSTR(REPLACE (Nome,'Produtos ',''),1,20)  WHERE Codigo BETWEEN '30000-4' AND   '30075-6'": AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Me.Hide
    MsgBox "SUCESSO !!!"
    '****************************************************************************************************************************
    Unload Me
    '****************************************************************************************************************************
End Sub
Private Sub Incluir()
    '****************************************************************************************************************************
    LblProd = "CHECANDO PRODUTO : " + Produto: DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT Codigo FROM CadProduto WHERE Codigo = " + MSqlStr("30001-2")
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        SQL = " INSERT INTO CADPRODUTO(" + Chr(13)
        SQL = SQL + " CODIGO," + Chr(13)
        SQL = SQL + " ESPECIE," + Chr(13)
        SQL = SQL + " CLASSE," + Chr(13)
        SQL = SQL + " GRUPO," + Chr(13)
        SQL = SQL + " ESPECIFICACAO," + Chr(13)
        SQL = SQL + " CLASSIFICACAO," + Chr(13)
        SQL = SQL + " NOME," + Chr(13)
        SQL = SQL + " REFERENCIA," + Chr(13)
        SQL = SQL + " NOMEREDUZIDO," + Chr(13)
        SQL = SQL + " NOMECOMPLEMENTAR," + Chr(13)
        SQL = SQL + " CAPACIDADE," + Chr(13)
        SQL = SQL + " UNIDADE," + Chr(13)
        SQL = SQL + " EAN13," + Chr(13)
        SQL = SQL + " DUM14," + Chr(13)
        SQL = SQL + " PESOLIQUIDO," + Chr(13)
        SQL = SQL + " PESOBRUTO," + Chr(13)
        SQL = SQL + " ARMAZENAGEM," + Chr(13)
        SQL = SQL + " MINIMO," + Chr(13)
        SQL = SQL + " MAXIMO," + Chr(13)
        SQL = SQL + " PLANILHA," + Chr(13)
        SQL = SQL + " ETIQUETAQTD," + Chr(13)
        SQL = SQL + " ETIQUETATIPO," + Chr(13)
        SQL = SQL + " CONVERSORFATOR," + Chr(13)
        SQL = SQL + " COMPRAMINIMA," + Chr(13)
        SQL = SQL + " COMPRASEGURANCA," + Chr(13)
        SQL = SQL + " COMPRATMPREP," + Chr(13)
        SQL = SQL + " REPOSICAO," + Chr(13)
        SQL = SQL + " FRETE," + Chr(13)
        SQL = SQL + " FRETEVALOR," + Chr(13)
        SQL = SQL + " IPI," + Chr(13)
        SQL = SQL + " IPIVALOR," + Chr(13)
        SQL = SQL + " ICM," + Chr(13)
        SQL = SQL + " ICMVALOR," + Chr(13)
        SQL = SQL + " DESCONTO," + Chr(13)
        SQL = SQL + " DESCONTOVALOR," + Chr(13)
        SQL = SQL + " CUSTOPRAZO," + Chr(13)
        SQL = SQL + " CUSTOVISTA," + Chr(13)
        SQL = SQL + " MARGEM," + Chr(13)
        SQL = SQL + " VENDA," + Chr(13)
        SQL = SQL + " DATAAJUSTE," + Chr(13)
        SQL = SQL + " PROMOCAO," + Chr(13)
        SQL = SQL + " LISTA," + Chr(13)
        SQL = SQL + " ULTIMAALTERACAO," + Chr(13)
        SQL = SQL + " DECRETO," + Chr(13)
        SQL = SQL + " SITUACAO," + Chr(13)
        SQL = SQL + " DIP," + Chr(13)
        SQL = SQL + " CADASTRO," + Chr(13)
        SQL = SQL + " TABELA," + Chr(13)
        SQL = SQL + " DEMANDAMEDIA," + Chr(13)
        SQL = SQL + " DEMANDATRIMESTRAL," + Chr(13)
        SQL = SQL + " GIRO," + Chr(13)
        SQL = SQL + " DEMANDAANUAL," + Chr(13)
        SQL = SQL + " COMPRAFATOR," + Chr(13)
        SQL = SQL + " CONVERSORUNIDADE," + Chr(13)
        SQL = SQL + " CLASSIFICACAOOLD," + Chr(13)
        SQL = SQL + " CUSTOICMS," + Chr(13)
        SQL = SQL + " DEBITOIPI," + Chr(13)
        SQL = SQL + " CREDITOICMS," + Chr(13)
        SQL = SQL + " EAN," + Chr(13)
        SQL = SQL + " VINCULO," + Chr(13)
        SQL = SQL + " DESCONTONF," + Chr(13)
        SQL = SQL + " DESCONTOMERCADORIA," + Chr(13)
        SQL = SQL + " CUSTOFINAL," + Chr(13)
        SQL = SQL + " DEPARTAMENTO," + Chr(13)
        SQL = SQL + " CREDITOPIS," + Chr(13)
        SQL = SQL + " CREDITOPISPER," + Chr(13)
        SQL = SQL + " CREDITOCOFINS," + Chr(13)
        SQL = SQL + " CREDITOCOFINSPER," + Chr(13)
        SQL = SQL + " SITUACAOFE," + Chr(13)
        SQL = SQL + " CUSTODIRETO," + Chr(13)
        SQL = SQL + " GEMSSAIDA," + Chr(13)
        SQL = SQL + " ATIVO," + Chr(13)
        SQL = SQL + " IBAMA," + Chr(13)
        SQL = SQL + " VENDAME," + Chr(13)
        SQL = SQL + " TIPOENTVISTA," + Chr(13)
        SQL = SQL + " TIPOENTPRAZO," + Chr(13)
        SQL = SQL + " TIPOENTVISTAOU," + Chr(13)
        SQL = SQL + " TIPOENTPRAZOOU," + Chr(13)
        SQL = SQL + " ORCAMENTOVALOR," + Chr(13)
        SQL = SQL + " ORCAMENTODATA," + Chr(13)
        SQL = SQL + " COMISSAOTIPO," + Chr(13)
        SQL = SQL + " CUSTOBASE," + Chr(13)
        SQL = SQL + " COMISSAOTABELA," + Chr(13)
        SQL = SQL + " CUSTOTRANSFERENCIA," + Chr(13)
        SQL = SQL + " CUSTODEVOLUCAO," + Chr(13)
        SQL = SQL + " REPOSICAOCX," + Chr(13)
        SQL = SQL + " FRETETIPO," + Chr(13)
        SQL = SQL + " SETOR," + Chr(13)
        SQL = SQL + " DESCATACADO," + Chr(13)
        SQL = SQL + " CAMPANHA," + Chr(13)
        SQL = SQL + " ESTOQUE," + Chr(13)
        SQL = SQL + " GCCATEGORIASUB," + Chr(13)
        SQL = SQL + " GCSEGMENTOSUB," + Chr(13)
        SQL = SQL + " GCSUBITEMSUB," + Chr(13)
        SQL = SQL + " DESDOBRASAIDA," + Chr(13)
        SQL = SQL + " DESDOBRAENTRADA," + Chr(13)
        SQL = SQL + " SINTEGRAIPI," + Chr(13)
        SQL = SQL + " SINTEGRAICM," + Chr(13)
        SQL = SQL + " SINTEGRAREDUCAO," + Chr(13)
        SQL = SQL + " NAOTROCAFOR," + Chr(13)
        SQL = SQL + " NAOTROCACLI," + Chr(13)
        SQL = SQL + " TABELADO," + Chr(13)
        SQL = SQL + " COMPRAFILIAL," + Chr(13)
        SQL = SQL + " RECEBEDEVOLVE," + Chr(13)
        SQL = SQL + " NAOCOMERCIALIZAVEL," + Chr(13)
        SQL = SQL + " ASSOCIADO," + Chr(13)
        SQL = SQL + " CF," + Chr(13)
        SQL = SQL + " COEFPRECO," + Chr(13)
        SQL = SQL + " CAMPANHA2," + Chr(13)
        SQL = SQL + " ISS," + Chr(13)
        SQL = SQL + " MINMAXCALC," + Chr(13)
        SQL = SQL + " VOLUME," + Chr(13)
        SQL = SQL + " CMV," + Chr(13)
        SQL = SQL + " SITUACAOPISCOFINSENT," + Chr(13)
        SQL = SQL + " SITUACAOPISCOFINSSAI," + Chr(13)
        SQL = SQL + " SITUACAOIPI," + Chr(13)
        SQL = SQL + " ST," + Chr(13)
        SQL = SQL + " STVALOR," + Chr(13)
        SQL = SQL + " NATREC," + Chr(13)
        SQL = SQL + " EXIPI," + Chr(13)
        SQL = SQL + " ATIVIDADE," + Chr(13)
        SQL = SQL + " CODTIPOPRODUTO," + Chr(13)
        SQL = SQL + " TIPOPRODUTO," + Chr(13)
        SQL = SQL + " CEST," + Chr(13)
        SQL = SQL + " ANP," + Chr(13)
        SQL = SQL + " EXCECAO)" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + " '30001-2'," + Chr(13)
        SQL = SQL + " '0'," + Chr(13)
        SQL = SQL + " '00000'," + Chr(13)
        SQL = SQL + " '00000'," + Chr(13)
        SQL = SQL + " '000'," + Chr(13)
        SQL = SQL + " '80001000'," + Chr(13)
        SQL = SQL + " 'PRODUTOS TRIB.18.00%'," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " 'PRODUTOS TRIB.18.00%'," + Chr(13)
        SQL = SQL + " 'PRODUTOS TRIB.18.00%'," + Chr(13)
        SQL = SQL + " '1X1'," + Chr(13)
        SQL = SQL + " 'UN'," + Chr(13)
        SQL = SQL + " '0000000000000'," + Chr(13)
        SQL = SQL + " '00000000000000'," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " 1," + Chr(13)
        SQL = SQL + " 'I'," + Chr(13)
        SQL = SQL + " 1," + Chr(13)
        SQL = SQL + " 1," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 5," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " TO_DATE ('09/10/2006','DD/MM/RRRR')," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " TO_DATE ('09/10/2006','DD/MM/RRRR')," + Chr(13)
        SQL = SQL + " '0001'," + Chr(13)
        SQL = SQL + " '000'," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " TO_DATE ('09/10/2006','DD/MM/RRRR')," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 30," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 1," + Chr(13)
        SQL = SQL + " 'UN'," + Chr(13)
        SQL = SQL + " '80001000'," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " '0000000000000'," + Chr(13)
        SQL = SQL + " '30001-2'," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " '00'," + Chr(13)
        SQL = SQL + " '1'," + Chr(13)
        SQL = SQL + " 1.65," + Chr(13)
        SQL = SQL + " '1'," + Chr(13)
        SQL = SQL + " 7.6," + Chr(13)
        SQL = SQL + " '000'," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " 'X'," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " NULL," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " '00'," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 18," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " '000'," + Chr(13)
        SQL = SQL + " '03'," + Chr(13)
        SQL = SQL + " '03'," + Chr(13)
        SQL = SQL + " '90'," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " '101'," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " '00'," + Chr(13)
        SQL = SQL + " 0," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " ''," + Chr(13)
        SQL = SQL + " '')" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Codigo FROM CadProduto WHERE Codigo = " + MSqlStr(Produto)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       Set TblCons = Nothing
       Exit Sub
    End If
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + UsuarioOracle + ".T" + UsuarioCodigo + "_XTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".T" + UsuarioCodigo + "_XTmp AS" + Chr(13)
    SQL = SQL + " SELECT * FROM   CadProduto WHERE Codigo = '30001-2'" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE " + UsuarioOracle + ".T" + UsuarioCodigo + "_XTmp SET Codigo = " + MSqlStr(Produto)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE " + UsuarioOracle + ".T" + UsuarioCodigo + "_XTmp SET Vinculo = " + MSqlStr(Produto)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE " + UsuarioOracle + ".T" + UsuarioCodigo + "_XTmp SET Referencia = NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO CadProduto SELECT * FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_XTmp" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
End Sub
Private Sub SemCadastro()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LblProd = "AJUSTANDO SEM CADASTRO : VENDAECFCUPOMITEM": DoEvents
    '****************************************************************************************************************************
    SQL = " DELETE  VendaEcfCupomItem" + Chr(13)
    SQL = SQL + " WHERE Produto IN (" + Chr(13)
    SQL = SQL + "                   SELECT Codigo" + Chr(13)
    SQL = SQL + "                   FROM   CadProduto" + Chr(13)
    SQL = SQL + "                   WHERE Referencia IN (" + Chr(13)
    SQL = SQL + "                                         SELECT Referencia FROM   CadProduto" + Chr(13)
    SQL = SQL + "                                         WHERE Codigo IN (SELECT Produto FROM   VendaEcfCupomItem)" + Chr(13)
    SQL = SQL + "                                         MINUS" + Chr(13)
    SQL = SQL + "                                         SELECT Referencia FROM   " + CaminhoSistemaTerceiros + ".VI_SL_Produtos" + Link + Chr(13)
    SQL = SQL + "                                        )" + Chr(13)
    SQL = SQL + "                  )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    LblProd = "AJUSTANDO SEM CADASTRO : VENDAECFPROD": DoEvents
    '****************************************************************************************************************************
    SQL = " DELETE  VendaEcfProd" + Chr(13)
    SQL = SQL + " WHERE Produto IN (" + Chr(13)
    SQL = SQL + "                   SELECT Codigo" + Chr(13)
    SQL = SQL + "                   FROM   CadProduto" + Chr(13)
    SQL = SQL + "                   WHERE Referencia IN (" + Chr(13)
    SQL = SQL + "                                         SELECT Referencia FROM   CadProduto" + Chr(13)
    SQL = SQL + "                                         WHERE Codigo IN (SELECT Produto FROM   VendaEcfCupomItem)" + Chr(13)
    SQL = SQL + "                                         MINUS" + Chr(13)
    SQL = SQL + "                                         SELECT Referencia FROM   " + CaminhoSistemaTerceiros + ".VI_SL_Produtos" + Link + Chr(13)
    SQL = SQL + "                                        )" + Chr(13)
    SQL = SQL + "                  )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    LblProd = "AJUSTANDO SEM CADASTRO : ESTGEMSITEM": DoEvents
    '****************************************************************************************************************************
    SQL = " DELETE  EstGemsItem" + Chr(13)
    SQL = SQL + " WHERE Produto IN (" + Chr(13)
    SQL = SQL + "                   SELECT Codigo" + Chr(13)
    SQL = SQL + "                   FROM   CadProduto" + Chr(13)
    SQL = SQL + "                   WHERE Referencia IN (" + Chr(13)
    SQL = SQL + "                                         SELECT Referencia FROM   CadProduto" + Chr(13)
    SQL = SQL + "                                         WHERE Codigo IN (SELECT Produto FROM   EstGemsItem)" + Chr(13)
    SQL = SQL + "                                         MINUS" + Chr(13)
    SQL = SQL + "                                         SELECT Referencia FROM   " + CaminhoSistemaTerceiros + ".VI_SL_Produtos" + Link + Chr(13)
    SQL = SQL + "                                       )" + Chr(13)
    SQL = SQL + "                  )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    LblProd = "AJUSTANDO SEM CADASTRO : VENDAPEDIDOITEM": DoEvents
    '****************************************************************************************************************************
    SQL = " DELETE  VendaPedidoItem" + Chr(13)
    SQL = SQL + " WHERE Produto IN (" + Chr(13)
    SQL = SQL + "                   SELECT Codigo" + Chr(13)
    SQL = SQL + "                   FROM   CadProduto" + Chr(13)
    SQL = SQL + "                   WHERE Referencia IN (" + Chr(13)
    SQL = SQL + "                                         SELECT Referencia FROM   CadProduto" + Chr(13)
    SQL = SQL + "                                         WHERE Codigo IN (SELECT Produto FROM   VendaPedidoItem)" + Chr(13)
    SQL = SQL + "                                         MINUS" + Chr(13)
    SQL = SQL + "                                         SELECT Referencia FROM   " + CaminhoSistemaTerceiros + ".VI_SL_Produtos" + Link + Chr(13)
    SQL = SQL + "                                       )" + Chr(13)
    SQL = SQL + "                   )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + UsuarioOracle + ".T" + UsuarioCodigo + "_XTmp"
    AbreTabela.SqlSELECT (SQL)
   '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".T" + UsuarioCodigo + "_XTmp AS" + Chr(13)
    SQL = SQL + " SELECT Codigo" + Chr(13)
    SQL = SQL + " FROM   CadProduto" + Chr(13)
    SQL = SQL + " WHERE Referencia IN (" + Chr(13)
    SQL = SQL + "                       SELECT Referencia FROM   CadProduto" + Chr(13)
    SQL = SQL + "                       MINUS" + Chr(13)
    SQL = SQL + "                       SELECT Referencia FROM    " + CaminhoSistemaTerceiros + ".VI_SL_Produtos" + Link + Chr(13)
    SQL = SQL + "                     )" + Chr(13)
    SQL = SQL + " AND   Codigo NOT IN (" + Chr(13)
    SQL = SQL + "                     '00000-0'," + Chr(13)
    SQL = SQL + "                     '30000-4'," + Chr(13)
    SQL = SQL + "                     '30001-2'," + Chr(13)
    SQL = SQL + "                     '30002-0'," + Chr(13)
    SQL = SQL + "                     '30003-9'," + Chr(13)
    SQL = SQL + "                     '30004-7'," + Chr(13)
    SQL = SQL + "                     '30005-5'," + Chr(13)
    SQL = SQL + "                     '30006-3'," + Chr(13)
    SQL = SQL + "                     '30007-1'," + Chr(13)
    SQL = SQL + "                     '30008-0'," + Chr(13)
    SQL = SQL + "                     '30009-8'," + Chr(13)
    SQL = SQL + "                     '30010-1'," + Chr(13)
    SQL = SQL + "                     '30011-0'," + Chr(13)
    SQL = SQL + "                     '30012-8'," + Chr(13)
    SQL = SQL + "                     '30013-6'," + Chr(13)
    SQL = SQL + "                     '30014-4'," + Chr(13)
    SQL = SQL + "                     '30015-2'," + Chr(13)
    SQL = SQL + "                     '30016-0'," + Chr(13)
    SQL = SQL + "                     '30017-9'," + Chr(13)
    SQL = SQL + "                     '30018-7'," + Chr(13)
    SQL = SQL + "                     '30019-0'," + Chr(13)
    SQL = SQL + "                     '30019-5'," + Chr(13)
    SQL = SQL + "                     '30020-9'," + Chr(13)
    SQL = SQL + "                     '30021-7'," + Chr(13)
    SQL = SQL + "                     '30022-5'," + Chr(13)
    SQL = SQL + "                     '30023-3'," + Chr(13)
    SQL = SQL + "                     '30024-1'," + Chr(13)
    SQL = SQL + "                     '30025-0'," + Chr(13)
    SQL = SQL + "                     '30026-8'," + Chr(13)
    SQL = SQL + "                     '30027-6'," + Chr(13)
    SQL = SQL + "                     '30028-4'," + Chr(13)
    SQL = SQL + "                     '30029-9'," + Chr(13)
    SQL = SQL + "                     '30030-6'," + Chr(13)
    SQL = SQL + "                     '30031-4'," + Chr(13)
    SQL = SQL + "                     '30032-2'," + Chr(13)
    SQL = SQL + "                     '30033-0'," + Chr(13)
    SQL = SQL + "                     '30034-9'," + Chr(13)
    SQL = SQL + "                     '30035-7'," + Chr(13)
    SQL = SQL + "                     '30036-5'," + Chr(13)
    SQL = SQL + "                     '30037-3'," + Chr(13)
    SQL = SQL + "                     '30038-1'," + Chr(13)
    SQL = SQL + "                     '30039-0'," + Chr(13)
    SQL = SQL + "                     '30040-3'," + Chr(13)
    SQL = SQL + "                     '30041-1'," + Chr(13)
    SQL = SQL + "                     '30042-0'," + Chr(13)
    SQL = SQL + "                     '30043-8'," + Chr(13)
    SQL = SQL + "                     '30044-6'," + Chr(13)
    SQL = SQL + "                     '30045-4'," + Chr(13)
    SQL = SQL + "                     '30046-2'," + Chr(13)
    SQL = SQL + "                     '30047-0'," + Chr(13)
    SQL = SQL + "                     '30048-9'," + Chr(13)
    SQL = SQL + "                     '30049-7'," + Chr(13)
    SQL = SQL + "                     '30050-0'," + Chr(13)
    SQL = SQL + "                     '30051-9'," + Chr(13)
    SQL = SQL + "                     '30052-7'," + Chr(13)
    SQL = SQL + "                     '30053-5'," + Chr(13)
    SQL = SQL + "                     '30054-3'," + Chr(13)
    SQL = SQL + "                     '30055-1'," + Chr(13)
    SQL = SQL + "                     '30056-0'," + Chr(13)
    SQL = SQL + "                     '30057-8'," + Chr(13)
    SQL = SQL + "                     '30058-6'," + Chr(13)
    SQL = SQL + "                     '30059-4'," + Chr(13)
    SQL = SQL + "                     '30060-8'," + Chr(13)
    SQL = SQL + "                     '30061-6'," + Chr(13)
    SQL = SQL + "                     '30062-4'," + Chr(13)
    SQL = SQL + "                     '30063-2'," + Chr(13)
    SQL = SQL + "                     '30064-0'," + Chr(13)
    SQL = SQL + "                     '30065-9'," + Chr(13)
    SQL = SQL + "                     '30066-7'," + Chr(13)
    SQL = SQL + "                     '30067-5'," + Chr(13)
    SQL = SQL + "                     '30068-3'," + Chr(13)
    SQL = SQL + "                     '30069-1'," + Chr(13)
    SQL = SQL + "                     '30070-5'," + Chr(13)
    SQL = SQL + "                     '30071-3'," + Chr(13)
    SQL = SQL + "                     '30072-1'," + Chr(13)
    SQL = SQL + "                     '30073-0'," + Chr(13)
    SQL = SQL + "                     '30074-8'," + Chr(13)
    SQL = SQL + "                     '30075-6'" + Chr(13)
    SQL = SQL + "                   )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    LblProd = "AJUSTANDO SEM CADASTRO : CADPRODUTO": DoEvents
    '****************************************************************************************************************************
    SQL = " DELETE CadProdutoSTribPis WHERE Produto IN (SELECT Codigo FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_XTmp)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE CadProdutoSTribCofins WHERE Produto IN (SELECT Codigo FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_XTmp)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE CadProdutoSTribIpi WHERE Produto IN (SELECT Codigo FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_XTmp)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE CadProdutoAliqIcms WHERE Produto IN (SELECT Codigo FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_XTmp)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE CadProdutoAliqPisCofins WHERE Produto IN (SELECT Codigo FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_XTmp)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE CadProdutoNatRec WHERE Produto IN (SELECT Codigo FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_XTmp)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE LivEstMixFiscal WHERE Codigo IN (SELECT Codigo FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_XTmp)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE CadProduto WHERE Codigo IN (SELECT Codigo FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_XTmp)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + UsuarioOracle + ".T" + UsuarioCodigo + "_XTmp"
    AbreTabela.SqlSELECT (SQL)
   '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Ajustar()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LblProd = "ANALISANDO PRODUTO : " + Produto: DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*) FROM EstGemsItem WHERE Produto = " + MSqlStr(Produto)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) <> 0 Then
       Set TblCons = Nothing
       Trocar
       GoTo ExitSub
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*) FROM VendaPedidoItem WHERE Produto = " + MSqlStr(Produto)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) <> 0 Then
       Set TblCons = Nothing
       Trocar
       GoTo ExitSub
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*) FROM VendaEcfCupomItem WHERE Produto = " + MSqlStr(Produto)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) <> 0 Then
       Set TblCons = Nothing
       Trocar
       GoTo ExitSub
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT COUNT(*) FROM VendaEcfCupomItem WHERE Produto = " + MSqlStr(Produto)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) <> 0 Then
       Set TblCons = Nothing
       Trocar
       GoTo ExitSub
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
ExitSub:
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Trocar()
    '****************************************************************************************************************************
    LblProd = "AJUSTANDO PRODUTO : " + Produto: DoEvents
    '****************************************************************************************************************************
    SQL = " DROP TABLE X_Tmp" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE X_Tmp AS" + Chr(13)
    SQL = SQL + " SELECT * FROM (" + Chr(13)
    SQL = SQL + "                 SELECT Codigo FROM   CodigoPadrao" + Chr(13)
    SQL = SQL + "                 MINUS" + Chr(13)
    SQL = SQL + "                 (" + Chr(13)
    SQL = SQL + "                   SELECT Codigo FROM   CadProduto" + Chr(13)
    SQL = SQL + "                   UNION" + Chr(13)
    SQL = SQL + "                   SELECT Produto FROM   EstGemsItem" + Chr(13)
    SQL = SQL + "                   UNION" + Chr(13)
    SQL = SQL + "                   SELECT Produto FROM   VendaPedidoItem" + Chr(13)
    SQL = SQL + "                   UNION" + Chr(13)
    SQL = SQL + "                   SELECT Produto FROM   VendaEcfProd" + Chr(13)
    SQL = SQL + "                   UNION" + Chr(13)
    SQL = SQL + "                   SELECT Produto FROM   VendaEcfCupomItem" + Chr(13)
    SQL = SQL + "                 )" + Chr(13)
    SQL = SQL + "               ) A" + Chr(13)
    SQL = SQL + " WHERE ROWNUM = 1" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE Y_Tmp" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE Y_Tmp AS SELECT * FROM   CadProduto WHERE Codigo = " + MSqlStr(Produto) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE Y_Tmp SET Codigo = (SELECT Codigo FROM   X_Tmp)" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE Y_Tmp SET Vinculo = Codigo" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE Y_Tmp SET Referencia = REPLACE (Codigo,'-','')" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO CadProduto SELECT * FROM   Y_Tmp" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE Y_Tmp" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE Y_Tmp AS SELECT * FROM   CadProdutoNatRec WHERE Produto = " + MSqlStr(Produto) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE Y_Tmp SET Produto = (SELECT Codigo FROM   X_Tmp)" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO CadProdutoNatRec SELECT * FROM   Y_Tmp" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE CadProdutoNatRec WHERE Produto = " + MSqlStr(Produto) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE Y_Tmp" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE Y_Tmp AS SELECT * FROM   CadProdutoSTribCofins WHERE Produto = " + MSqlStr(Produto) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE Y_Tmp SET Produto = (SELECT Codigo FROM   X_Tmp)" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO CadProdutoSTribCofins SELECT * FROM   Y_Tmp" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE CadProdutoSTribCofins WHERE Produto = " + MSqlStr(Produto) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE Y_Tmp" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE Y_Tmp AS SELECT * FROM   CadProdutoSTribPis WHERE Produto = " + MSqlStr(Produto) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE Y_Tmp SET Produto = (SELECT Codigo FROM   X_Tmp)" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO CadProdutoSTribPis SELECT * FROM   Y_Tmp" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE CadProdutoSTribPis WHERE Produto = " + MSqlStr(Produto) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE Y_Tmp" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE Y_Tmp AS SELECT * FROM   CadProdutoSTribIpi WHERE Produto = " + MSqlStr(Produto) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE Y_Tmp SET Produto = (SELECT Codigo FROM   X_Tmp)" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO CadProdutoSTribIpi SELECT * FROM   Y_Tmp" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE CadProdutoSTribIpi WHERE Produto = " + MSqlStr(Produto) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE EstGemsItem SET Produto = (SELECT Codigo FROM   X_Tmp) WHERE Produto = " + MSqlStr(Produto) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE EstGemsCaf SET Produto = (SELECT Codigo FROM   X_Tmp) WHERE Produto = " + MSqlStr(Produto) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE CafBens SET Produto = (SELECT Codigo FROM   X_Tmp) WHERE Produto = " + MSqlStr(Produto) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivEstMixFiscal SET Codigo = (SELECT Codigo FROM   X_Tmp) WHERE Codigo = " + MSqlStr(Produto) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE LivEstInvItem SET Produto = (SELECT Codigo FROM   X_Tmp) WHERE Produto = " + MSqlStr(Produto) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE CadProduto SET Vinculo = (SELECT Codigo FROM   X_Tmp) WHERE Vinculo = " + MSqlStr(Produto) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE VendaEcfCupomItem SET Produto = (SELECT Codigo FROM   X_Tmp) WHERE Produto = " + MSqlStr(Produto) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE EstGemsItem SET Produto = (SELECT Codigo FROM   X_Tmp) WHERE Produto = " + MSqlStr(Produto) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE VendaEcfProd SET Produto = (SELECT Codigo FROM   X_Tmp) WHERE Produto = " + MSqlStr(Produto) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " UPDATE VendaPedidoItem SET Produto = (SELECT Codigo FROM   X_Tmp) WHERE Produto = " + MSqlStr(Produto) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub


