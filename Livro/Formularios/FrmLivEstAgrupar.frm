VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivEstAgrupar 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Agrupamento das Movimentações dos Produtos "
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
   Icon            =   "FrmLivEstAgrupar.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6300
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6390
      Left            =   60
      TabIndex        =   5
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
         Left            =   120
         TabIndex        =   0
         Top             =   150
         Width           =   11280
         Begin VB.CommandButton CmdCancelar 
            Caption         =   "&Cancelar"
            Height          =   700
            Left            =   8330
            Picture         =   "FrmLivEstAgrupar.frx":08CA
            Style           =   1  'Graphical
            TabIndex        =   4
            Top             =   4530
            Width           =   2750
         End
         Begin VB.CommandButton CmdOk 
            Caption         =   "&Ok"
            Height          =   700
            Left            =   5580
            Picture         =   "FrmLivEstAgrupar.frx":1194
            Style           =   1  'Graphical
            TabIndex        =   3
            Top             =   4530
            Width           =   2750
         End
         Begin VB.TextBox TxtInicial 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   7020
            MaxLength       =   10
            TabIndex        =   2
            Top             =   4110
            Width           =   1200
         End
         Begin Threed.SSFrame SSFrame2 
            Height          =   4695
            Left            =   150
            TabIndex        =   6
            Top             =   120
            Width           =   5295
            _Version        =   65536
            _ExtentX        =   9349
            _ExtentY        =   8290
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
            Begin VB.Image Image2 
               BorderStyle     =   1  'Fixed Single
               Height          =   1995
               Left            =   1590
               Picture         =   "FrmLivEstAgrupar.frx":1A5E
               Stretch         =   -1  'True
               Top             =   1470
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
               Caption         =   "Esta rotina Agrupa as movimentações dos  Estoques Fiscais. descarregando no Produto Cabeça"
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
               Height          =   735
               Left            =   120
               TabIndex        =   7
               Top             =   330
               Width           =   5085
            End
         End
         Begin VBUProgressBarControl.VBUProgress Termometro 
            Height          =   300
            Left            =   120
            Top             =   5490
            Visible         =   0   'False
            Width           =   10905
            _ExtentX        =   19235
            _ExtentY        =   529
            BackColor       =   15790335
            ForeColor       =   0
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            FillColor       =   255
            Picture         =   "FrmLivEstAgrupar.frx":2969
            FillStyle       =   1
            Value           =   50
            CaptionStyle    =   1
         End
         Begin VB.Label LblFinal 
            Alignment       =   2  'Center
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   270
            Left            =   8820
            TabIndex        =   9
            Top             =   4110
            Width           =   1200
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   8430
            TabIndex        =   8
            Top             =   4140
            Width           =   120
         End
         Begin VB.Label LblAquisicao 
            AutoSize        =   -1  'True
            Caption         =   "&Data Inicial :"
            Height          =   210
            Left            =   6030
            TabIndex        =   1
            Top             =   4140
            Width           =   855
         End
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   3000
            Left            =   7020
            Picture         =   "FrmLivEstAgrupar.frx":2985
            Stretch         =   -1  'True
            Top             =   1005
            Width           =   3000
         End
      End
   End
End
Attribute VB_Name = "FrmLivEstAgrupar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
     '****************************************************************************************************************************
     ServerOk = "OK"
     Me.Height = 6885
     Me.Width = 11595
     Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
     '****************************************************************************************************************************
     Me.Show
     '****************************************************************************************************************************
     TxtInicial = CStr(TblWorkEmp("Data"))
     LblFinal = CStr(TblWorkEmp("Data"))
End Sub
Private Sub TxtInicial_GotFocus()
    TxtInicial.SelStart = 0
    TxtInicial.SelLength = Len(TxtInicial)
    TxtInicial.BackColor = &H80000016
End Sub
Private Sub TxtInicial_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtInicial_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtInicial_LostFocus()
    TxtInicial.BackColor = &H80000005
    If Len(TxtInicial) <> 0 Then
        Set Foco = Me.TxtInicial
        MascTip = "##/##/####": MascCpo = TxtInicial: Mascara: TxtInicial = MascRet
        If CDate(TxtInicial) > CDate(LblFinal) Then TxtInicial.SetFocus
    End If
End Sub
Private Sub CmdOk_Click()
    '****************************************************************************************************************************
    Me.Caption = "Selecionando Produtos para Ajustes ...": DoEvents
    '****************************************************************************************************************************
    SQL = " SELECT ROWID,Empresa,Produto,Data FROM LivEstMovimento" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(TxtInicial, LblFinal) + Chr(13)
    SQL = SQL + " AND   Produto IN(SELECT Produto FROM LivProdutoAgruparItem)" + Chr(13)
    SQL = SQL + " ORDER BY Produto"
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblAjuste = AbreTabela.SqlSELECT(SQL)
    If Not (TblAjuste.EOF) Then
        TblAjuste.MoveFirst
        While Not (TblAjuste.EOF)
            Me.Caption = "Ajustando Saldos do Produto  ..." + TblAjuste("Produto"): DoEvents
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            SQL = " SELECT Codigo FROM LivProdutoAgruparItem WHERE Produto = " + MSqlStr(TblAjuste("Produto"))
            Set TblConsPro = AbreTabela.SqlSELECT(SQL)
            NewProd = TblConsPro("Codigo")
            If Not (TblConsPro.EOF) Then
                '****************************************************************************************************************
                Arquivo.BeginTrans
                '****************************************************************************************************************
                SQL = " UPDATE LivEstMovimento SET" + Chr(13)
                SQL = SQL + " Produto = " + MSqlStr(NewProd) + Chr(13)
                SQL = SQL + " WHERE ROWID = " + MSqlStr(TblAjuste("ROWID")) + Chr(13)
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************************
                '****************************************************************************************************************
                SQL = " SELECT * FROM LivEstMovimentoFlag" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblAjuste("Empresa")) + Chr(13)
                SQL = SQL + " AND   Produto = " + MSqlStr(NewProd)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                '****************************************************************************************************************
                If TblCons.EOF Then
                    '************************************************************************************************************
                    SQL = " INSERT INTO LivEstMovimentoFlag (Empresa,Data,Produto)" + Chr(13)
                    SQL = SQL + " VALUES(" + Chr(13)
                    SQL = SQL + MSqlStr(TblAjuste("Empresa")) + "," + Chr(13)
                    SQL = SQL + MSqlDat(TblAjuste("Data")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(NewProd) + Chr(13)
                    SQL = SQL + "       )"
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                Else
                    If CDate(TblAjuste("Data")) < CDate(TblCons("Data")) Then
                        '********************************************************************************************************
                        SQL = " UPDATE LivEstMovimentoFlag SET" + Chr(13)
                        SQL = SQL + " Data = " + MSqlDat(TblAjuste("Data")) + Chr(13)
                        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblAjuste("Empresa")) + Chr(13)
                        SQL = SQL + " AND   Produto = " + MSqlStr(NewProd)
                        AbreTabela.SqlSELECT (SQL)
                        '********************************************************************************************************
                    End If
                End If
                '****************************************************************************************************************
                Arquivo.CommitTrans
                '****************************************************************************************************************
            End If
            '********************************************************************************************************************
            TblAjuste.MoveNext
        Wend
    End If
    Set TblAjuste = Nothing
    '****************************************************************************************************************************
    '**************************************** INVENTARIO ************************************************************************
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_JuntaInvTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_JuntaInvTmp AS" + Chr(13)
    SQL = SQL + " SELECT Data,Produto,SUM(Inicial) AS Inicial,SUM(InicialTotal) AS InicialTotal,SUM(Quantidade) AS Quantidade,SUM(CustoTotal) AS Total FROM LivEstMovimento" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(TxtInicial, LblFinal) + Chr(13)
    SQL = SQL + " AND   Tipo = " + MSqlStr("INVENTARIO") + Chr(13)
    SQL = SQL + " GROUP BY Data,Produto" + Chr(13)
    SQL = SQL + " HAVING COUNT(*) > 1"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE LivEstMovimento" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Data " + MSqlDatBt(TxtInicial, LblFinal) + Chr(13)
    SQL = SQL + " AND   Tipo = " + MSqlStr("INVENTARIO") + Chr(13)
    SQL = SQL + " AND   Produto IN (SELECT Produto FROM  " + "T" + UsuarioCodigo + "_JuntaInvTmp)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT * FROM  " + "T" + UsuarioCodigo + "_JuntaInvTmp"
    Set TblConsInv = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsInv.EOF) Then
        TblConsInv.MoveFirst
        While Not (TblConsInv.EOF)
            SQL = " INSERT INTO LivEstMovimento NOLOGGING (" + Chr(13)
            SQL = SQL + " Registro," + Chr(13)
            SQL = SQL + " Data," + Chr(13)
            SQL = SQL + " Gems," + Chr(13)
            SQL = SQL + " Empresa," + Chr(13)
            SQL = SQL + " Tipo," + Chr(13)
            SQL = SQL + " Produto," + Chr(13)
            SQL = SQL + " Inicial," + Chr(13)
            SQL = SQL + " InicialCM," + Chr(13)
            SQL = SQL + " InicialTotal," + Chr(13)
            SQL = SQL + " Quantidade," + Chr(13)
            SQL = SQL + " Unitario," + Chr(13)
            SQL = SQL + " Ipi," + Chr(13)
            SQL = SQL + " Icms," + Chr(13)
            SQL = SQL + " PisCofins," + Chr(13)
            SQL = SQL + " SegFrete," + Chr(13)
            SQL = SQL + " Custo," + Chr(13)
            SQL = SQL + " CustoTotal," + Chr(13)
            SQL = SQL + " Final," + Chr(13)
            SQL = SQL + " FinalCM," + Chr(13)
            SQL = SQL + " FinalTotal," + Chr(13)
            SQL = SQL + " CustoOk)" + Chr(13)
            SQL = SQL + " VALUES(" + Chr(13)
            SQL = SQL + MSqlStr(PSqlRegTimer(15)) + "," + Chr(13)                                   'Registro
            SQL = SQL + MSqlDat(TblConsInv("Data")) + "," + Chr(13)                                 'Data
            SQL = SQL + MSqlStr("00000000") + "," + Chr(13)                                         'Gems
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                              'Empresa
            SQL = SQL + MSqlStr("INVENTARIO") + "," + Chr(13)                                       'Tipo
            SQL = SQL + MSqlStr(TblConsInv("Produto")) + "," + Chr(13)                              'Produto
            SQL = SQL + MSqlNum(TblConsInv("Inicial")) + "," + Chr(13)                              'Inicial
             If TblConsInv("Inicial") <> 0 Then
               Unitario = TblConsInv("InicialTotal") / TblConsInv("Inicial")
            Else
               Unitario = 0
            End If
            SQL = SQL + MSqlNum(Unitario) + "," + Chr(13)                                           'InicialCM
            SQL = SQL + MSqlNum(TblConsInv("InicialTotal")) + "," + Chr(13)                         'InicialTotal
            SQL = SQL + MSqlNum(TblConsInv("Quantidade")) + "," + Chr(13)                           'Quantidade
            If TblConsInv("Quantidade") <> 0 Then
               Unitario = TblConsInv("Total") / TblConsInv("Quantidade")
            Else
               Unitario = 0
            End If
            SQL = SQL + MSqlNum(Unitario) + "," + Chr(13)                                           'Unitario
            SQL = SQL + MSqlNum(ValorIpi) + "," + Chr(13)                                           'Ipi
            SQL = SQL + MSqlNum(ValorIcms + ValorIcmsSt) + "," + Chr(13)                            'Icms
            SQL = SQL + MSqlNum(ValorPis + ValorCofins) + "," + Chr(13)                             'PisCofins
            SQL = SQL + MSqlNum(ValorDespAces + ValorSegFrete) + "," + Chr(13)                      'SegFrete
            SQL = SQL + MSqlNum(Unitario) + "," + Chr(13)                                           'Custo
            SQL = SQL + MSqlNum(TblConsInv("Total")) + "," + Chr(13)                                'CustoTotal
            SQL = SQL + MSqlNum(TblConsInv("Quantidade")) + "," + Chr(13)                           'Final
            SQL = SQL + MSqlNum(Unitario) + "," + Chr(13)                                           'FinalCM
            SQL = SQL + MSqlNum(TblConsInv("Total")) + "," + Chr(13)                                'FinalTotal
            SQL = SQL + MSqlStr("N") + ")"                                                          'CustoOk
            '********************************************************************************************************************
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            TblConsInv.MoveNext
            '********************************************************************************************************************
        Wend
    End If
    '****************************************************************************************************************************
    Set TblConsInv = Nothing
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
    SQL = " SELECT * FROM " + "T" + UsuarioCodigo + "_LivEstMovimentoFlagTmp" + Chr(13)
    SQL = SQL + " ORDER BY Produto"
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblAjuste = AbreTabela.SqlSELECT(SQL)
    If Not (TblAjuste.EOF) Then
        TblAjuste.MoveFirst
        While Not (TblAjuste.EOF)
            '********************************************************************************************************************
            Me.Caption = "Ajustando Saldos do Produto  ..." + TblAjuste("Produto"): DoEvents
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Call AjustarEstoque("LivEstMovimento", TblWorkEmp("Empresa"), TblAjuste("Produto"), TblAjuste("Data"))
            '********************************************************************************************************************
            TblAjuste.MoveNext
        Wend
    End If
    '****************************************************************************************************************************
    SQL = " DELETE LivEstMovimentoFlag" + Chr(13)
    SQL = SQL + " WHERE (Empresa,Produto,Data) IN (SELECT Empresa,Produto,Data FROM " + "T" + UsuarioCodigo + "_LivEstMovimentoFlagTmp)"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Max
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Unload Me
End Sub
Private Sub CmdCancelar_Click()
    Unload Me
End Sub
'*********************************************************************************************************************************
Private Sub Form_Unload(Cancel As Integer)
   ServerOk = ""
End Sub



