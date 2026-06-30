VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivCiapMov 
   Caption         =   "Integração de Lançamentos CIAP"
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
   Icon            =   "FrmLivCiapMov.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6345
      Left            =   60
      TabIndex        =   0
      Top             =   0
      Width           =   11415
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   315
         Left            =   720
         Top             =   4470
         Visible         =   0   'False
         Width           =   9915
         _ExtentX        =   17489
         _ExtentY        =   556
         ForeColor       =   8421631
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   255
         Picture         =   "FrmLivCiapMov.frx":030A
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   2
      End
      Begin VB.Frame Frame2 
         Height          =   4275
         Left            =   1650
         TabIndex        =   1
         Top             =   150
         Width           =   8175
         Begin VB.OptionButton OptOpcao 
            Caption         =   "EX-Crédito Extemporâneo"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Index           =   0
            Left            =   350
            TabIndex        =   2
            Top             =   600
            Width           =   7000
         End
         Begin VB.OptionButton OptOpcao 
            Caption         =   "Calcular Todos os Tipos"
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
            Index           =   99
            Left            =   350
            TabIndex        =   11
            Top             =   3740
            Value           =   -1  'True
            Width           =   7000
         End
         Begin VB.OptionButton OptOpcao 
            Caption         =   "OT-Outras Saídas do Imobilizado"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Index           =   8
            Left            =   350
            TabIndex        =   10
            Top             =   3000
            Width           =   7000
         End
         Begin VB.OptionButton OptOpcao 
            Caption         =   "PE-Perecimento,Extravio ou Deterioração  "
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Index           =   7
            Left            =   350
            TabIndex        =   9
            Top             =   2700
            Width           =   7000
         End
         Begin VB.OptionButton OptOpcao 
            Caption         =   "AT-Alienação e Transferência"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Index           =   6
            Left            =   350
            TabIndex        =   8
            Top             =   2400
            Width           =   7000
         End
         Begin VB.OptionButton OptOpcao 
            Caption         =   "IM-Imobilização de Bens Individual"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Index           =   1
            Left            =   350
            TabIndex        =   3
            Top             =   900
            Width           =   7000
         End
         Begin VB.OptionButton OptOpcao 
            Caption         =   "IA-Imobilização de Bens em Formação"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Index           =   2
            Left            =   350
            TabIndex        =   4
            Top             =   1200
            Width           =   7000
         End
         Begin VB.OptionButton OptOpcao 
            Caption         =   "BA-Baixa de Bens"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Index           =   5
            Left            =   350
            TabIndex        =   7
            Top             =   2100
            Width           =   7000
         End
         Begin VB.OptionButton OptOpcao 
            Caption         =   "CI-Conclusão Imobilizado"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Index           =   4
            Left            =   350
            TabIndex        =   6
            Top             =   1800
            Width           =   7000
         End
         Begin VB.OptionButton OptOpcao 
            Caption         =   "SI-Saldo Inicial de Bens (Movimento do Mês)"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   300
            Index           =   3
            Left            =   350
            TabIndex        =   5
            Top             =   1500
            Width           =   7000
         End
      End
      Begin Threed.SSCommand CmdCancel 
         Height          =   960
         Left            =   5700
         TabIndex        =   13
         ToolTipText     =   "Sair"
         Top             =   4980
         Width           =   4995
         _Version        =   65536
         _ExtentX        =   8819
         _ExtentY        =   1693
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivCiapMov.frx":0326
      End
      Begin Threed.SSCommand CmdOk 
         Height          =   960
         Left            =   630
         TabIndex        =   12
         ToolTipText     =   "Localizar"
         Top             =   4980
         Width           =   4995
         _Version        =   65536
         _ExtentX        =   8819
         _ExtentY        =   1693
         _StockProps     =   78
         Outline         =   0   'False
         Picture         =   "FrmLivCiapMov.frx":0640
      End
   End
End
Attribute VB_Name = "FrmLivCiapMov"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    CmdOk_Click
End Sub
Private Sub CmdOk_Click()
    '****************************************************************************************************
    SQL = " SELECT * FROM LivCiapFatorItem" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    Set TblFator = AbreTabela.SqlSELECT(SQL)
    If TblFator.EOF Then
       Me.Hide
       MsgBox "Não Existe Fator para o Mês : " + Format(TblWorkEmp("Data"), "MMYY"), vbExclamation, "Atenção !!!"
       Me.Show: DoEvents
       FrmLivCiapFator.Show
       Set TblFator = Nothing
       Unload Me
       Exit Sub
    End If
    Set TblFator = Nothing
    Titulo = Me.Caption
    If OptOpcao(99).Value = True Then
        EX_Extemporaneo
        IM_Individual
        IA_Bens
        SI_Bens
        CI_Conclusao
        BA_Baixa
        AT_Alienacao
        PE_Perecimento
        OT_Outras
        Me.Caption = Titulo: DoEvents
        MsgBox "Concluído com sucesso !!!", vbInformation, "Atenção !!!"
        Unload Me
        Exit Sub
    End If
    If OptOpcao(0).Value = True Then EX_Extemporaneo
    If OptOpcao(1).Value = True Then IM_Individual
    If OptOpcao(2).Value = True Then IA_Bens
    If OptOpcao(3).Value = True Then SI_Bens
    If OptOpcao(4).Value = True Then CI_Conclusao
    If OptOpcao(5).Value = True Then BA_Baixa
    If OptOpcao(6).Value = True Then AT_Alienacao
    If OptOpcao(7).Value = True Then PE_Perecimento
    If OptOpcao(8).Value = True Then OT_Outras
    Me.Caption = Titulo: DoEvents
    Unload Me
End Sub
Private Sub EX_Extemporaneo()
    Me.Caption = "EX-Crédito Extemporâneo": DoEvents
    '****************************************************************************************************
    SQL = "DELETE LivCiapMov" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Tipo = 'EX'"
    SQL = SQL + " AND   Registro IN (SELECT C.Registro FROM CafBens C, LivCiapCaf L "
    SQL = SQL + "                    WHERE C.Registro = L.Registro" + Chr(13)
    SQL = SQL + "                    AND   L.DataEscrituracao " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "                    AND   C.ExtemporaneoFinal " + MSqlDatBt(MDataPri(MDataAnt(TblWorkEmp("Data"))), MDataUlt(MDataAnt(TblWorkEmp("Data")))) + ")" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " L.Empresa AS Empresa," + Chr(13)
    SQL = SQL + " L.Registro AS Registro," + Chr(13)
    SQL = SQL + " L.FornecedorNome AS FornecedorNome," + Chr(13)
    SQL = SQL + " L.NumDocEntrada AS NumDocEntrada," + Chr(13)
    SQL = SQL + " L.NumLivroEntrada AS NumLivroEntrada," + Chr(13)
    SQL = SQL + " L.NumFolhaLivro AS NumFolhaLivro," + Chr(13)
    SQL = SQL + " L.DataEntrada AS DataEntrada," + Chr(13)
    SQL = SQL + " L.ValorCredito AS ValorCredito," + Chr(13)
    SQL = SQL + " L.NumDocSaida AS NumDocSaida," + Chr(13)
    SQL = SQL + " L.TabelaFator AS TabelaFator," + Chr(13)
    SQL = SQL + " L.MesEs AS MesEs," + Chr(13)
    SQL = SQL + " L.ValorCreditoOk AS ValorCreditoOk," + Chr(13)
    SQL = SQL + " L.Observacao AS Observacao," + Chr(13)
    SQL = SQL + " L.ValorCreditoSt AS ValorCreditoSt," + Chr(13)
    SQL = SQL + " L.ValorCreditoCt AS ValorCreditoCt," + Chr(13)
    SQL = SQL + " L.ValorCreditoDa AS ValorCreditoDa," + Chr(13)
	SQL = SQL + " L.ValorIcmsDifal AS ValorIcmsDifal," + Chr(13)
    SQL = SQL + " L.Produto AS Produto," + Chr(13)
    SQL = SQL + " L.ItemNf AS ItemNf," + Chr(13)
    SQL = SQL + " L.Fornecedor AS Fornecedor," + Chr(13)
    SQL = SQL + " L.Documento AS Documento," + Chr(13)
    SQL = SQL + " L.Modelo AS Modelo," + Chr(13)
    SQL = SQL + " L.Serie AS Serie," + Chr(13)
    SQL = SQL + " L.ChaveNfe AS ChaveNfe," + Chr(13)
    SQL = SQL + " L.Classificacao AS Classificacao," + Chr(13)
    SQL = SQL + " L.Parcela AS Parcela," + Chr(13)
    SQL = SQL + " L.DataEscrituracao AS DataEscrituracao," + Chr(13)
    SQL = SQL + " C.ExtemporaneoInicial AS ExtemporaneoInicial," + Chr(13)
    SQL = SQL + " C.ExtemporaneoFinal AS ExtemporaneoFinal" + Chr(13)
    SQL = SQL + " FROM LivCiapCaf L,CafBens C" + Chr(13)
    SQL = SQL + " WHERE L.Empresa = C.Empresa" + Chr(13)
    SQL = SQL + " AND   L.Registro = C.Registro" + Chr(13)
    SQL = SQL + " AND   L.DataEscrituracao " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   C.ExtemporaneoFinal " + MSqlDatBt(MDataPri(MDataAnt(TblWorkEmp("Data"))), MDataUlt(MDataAnt(TblWorkEmp("Data")))) + Chr(13)
    SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   L.Registro IN (SELECT Registro FROM CafBens WHERE DataEscrituracao >= DataBase)" + Chr(13)
    SQL = SQL + " AND   L.Registro NOT IN (SELECT Registro FROM CafBens WHERE EmFormacao = 'X')" + Chr(13)
    SQL = SQL + " AND   L.Registro NOT IN (SELECT Registro FROM CafBens WHERE DataBaixa <" + MSqlDat(MDataPri(TblWorkEmp("Data"))) + ")" + Chr(13)
'   SQL = SQL + " AND   L.Registro = '0200001-00'" + Chr(13)  '<<<---- TESTE
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Set TblImobilizacao = AbreTabela.SqlSELECT(SQL)
    If Not (TblImobilizacao.EOF) Then
        TblImobilizacao.MoveFirst
        While Not (TblImobilizacao.EOF)
            DataCalc = Format(TblImobilizacao("ExtemporaneoInicial"), "MMYY")
            DataCalcFim = Format(TblImobilizacao("ExtemporaneoFinal"), "MMYY")
            '****************************************************************************************************
            While Not (MDataInv(DataCalc) > MDataInv(DataCalcFim))
                SQL = " SELECT COUNT(*) AS ParcelasOk FROM LivCiapCafItem" + Chr(13)
                SQL = SQL + " WHERE SUBSTR(MesAno,3,2)||SUBSTR(MesAno,1,2) <  " + MSqlStr(MDataInv(DataCalc)) + Chr(13)
                SQL = SQL + " AND Registro = " + MSqlStr(TblImobilizacao("Registro"))
                Set TblApropriadoOk = AbreTabela.SqlSELECT(SQL)
                ParcelasOk = MVal(TblApropriadoOk("ParcelasOk"))
                ValorApropriadoOk = Round((TblImobilizacao("ValorCredito") + TblImobilizacao("ValorCreditoSt") + TblImobilizacao("ValorCreditoCt") + TblImobilizacao("ValorCreditoDa")) / TblImobilizacao("Parcela"), 2) * ParcelasOk
                Set TblApropriadoOk = Nothing
                '****************************************************************************************************
                SQL = " INSERT INTO LivCiapMov (" + Chr(13)
                SQL = SQL + " Sequencia ," + Chr(13)
                SQL = SQL + " Registro ," + Chr(13)
                SQL = SQL + " Empresa ," + Chr(13)
                SQL = SQL + " Data ," + Chr(13)
                SQL = SQL + " Tipo ," + Chr(13)
                SQL = SQL + " Observacao ," + Chr(13)
                SQL = SQL + " Produto ," + Chr(13)
                SQL = SQL + " Parcela," + Chr(13)
                SQL = SQL + " Inicial," + Chr(13)
                SQL = SQL + " Debito," + Chr(13)
                SQL = SQL + " Credito," + Chr(13)
                SQL = SQL + " Final," + Chr(13)
                SQL = SQL + " Componente" + Chr(13)
                SQL = SQL + ")" + Chr(13)
                SQL = SQL + " VALUES (" + Chr(13)
                SQL = SQL + MSqlStr(PFormat(PSqlMaxReg("LivCiapMov", "Sequencia") + 1, "##########")) + "," + Chr(13)  ' Sequencia
                SQL = SQL + MSqlStr(TblImobilizacao("Registro")) + "," + Chr(13)                                       ' Registro
                SQL = SQL + MSqlStr(TblImobilizacao("Empresa")) + "," + Chr(13)                                        ' Empresa
                SQL = SQL + MSqlDat(MDataPri(DataCalc)) + "," + Chr(13)                                                ' Data
                SQL = SQL + MSqlStr("EX") + "," + Chr(13)                                                              ' Tipo
                Obs = ""
                If ValorApropriadoOk <> 0 Then
                   Obs = "-VR.NÃO APROPRIADO R$ " + MTrim(PFormat(ValorApropriadoOk, "9999999#,##"))
                End If
                SQL = SQL + MSqlStr("APROPRIAÇÃO INICIAL" + Obs) + "," + Chr(13)                                       ' Observacao
                SQL = SQL + MSqlStr(TblImobilizacao("Produto")) + "," + Chr(13)                                        ' Produto
                SQL = SQL + MSqlNum(PFormat(ParcelasOk + 1, "##")) + "," + Chr(13)                                     ' Parcela
                SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                 ' Inicial
                Debito = Round((TblImobilizacao("ValorCredito") + TblImobilizacao("ValorCreditoSt") + TblImobilizacao("ValorCreditoCt") + TblImobilizacao("ValorCreditoDa") + TblImobilizacao("ValorIcmsDifal")) / TblImobilizacao("Parcela"), 2)
                SQL = SQL + MSqlNum(Debito) + "," + Chr(13)                                                            ' Debito
                Credito = (TblImobilizacao("ValorCredito") + TblImobilizacao("ValorCreditoSt") + TblImobilizacao("ValorCreditoCt") + TblImobilizacao("ValorCreditoDa") + TblImobilizacao("ValorIcmsDifal")) - ValorApropriadoOk
                SQL = SQL + MSqlNum(Credito) + "," + Chr(13)                                                           ' Credito
                SQL = SQL + MSqlNum(Credito - Debito) + "," + Chr(13)                                                  ' Final
                SQL = SQL + MSqlStr("0000000000") + ")"                                                                ' Componente
                AbreTabela.SqlSELECT (SQL)
                '****************************************************************************************************
                DataCalc = MDataPrx(DataCalc)
            Wend
            TblImobilizacao.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Set TblImobilizacao = Nothing
    Termometro.Visible = False
    If OptOpcao(99).Value = False Then
        MsgBox "Concluído com sucesso !!!", vbInformation, "Atenção !!!"
    End If
End Sub
Private Sub IM_Individual()
    Me.Caption = "IM-Imobilização de Bens Individual": DoEvents
    '****************************************************************************************************
    SQL = "DELETE LivCiapMov" + Chr(13)
    SQL = SQL + " WHERE Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND Tipo = 'IM'"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************
    SQL = " SELECT * FROM LivCiapCaf" + Chr(13)
    SQL = SQL + " WHERE DataEscrituracao " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND Registro IN (SELECT Registro FROM CafBens WHERE DataEscrituracao >= DataBase)" + Chr(13)
    SQL = SQL + " AND Registro NOT IN (SELECT Registro FROM CafBens WHERE EmFormacao = 'X')"
    SQL = SQL + " AND Registro NOT IN (SELECT Registro FROM CafBens WHERE DataBaixa <" + MSqlDat(MDataPri(TblWorkEmp("Data"))) + ")" + Chr(13)
'    SQL = SQL + " AND Registro = '0200001-00'" + Chr(13)  '<<<---- TESTE
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Set TblImobilizacao = AbreTabela.SqlSELECT(SQL)
    If Not (TblImobilizacao.EOF) Then
        TblImobilizacao.MoveFirst
        While Not (TblImobilizacao.EOF)
            '****************************************************************************************************
            SQL = " SELECT COUNT(*) AS ParcelasOk FROM LivCiapCafItem" + Chr(13)
            SQL = SQL + " WHERE SUBSTR(MesAno,3,2)||SUBSTR(MesAno,1,2) <  " + MSqlStr(Format(TblWorkEmp("Data"), "YYMM")) + Chr(13)
            SQL = SQL + " AND Registro = " + MSqlStr(TblImobilizacao("Registro"))
            Set TblApropriadoOk = AbreTabela.SqlSELECT(SQL)
            ParcelasOk = MVal(TblApropriadoOk("ParcelasOk"))
            ValorApropriadoOk = Round((TblImobilizacao("ValorCredito") + TblImobilizacao("ValorCreditoSt") + TblImobilizacao("ValorCreditoCt") + TblImobilizacao("ValorCreditoDa") + TblImobilizacao("ValorIcmsDifal")) / TblImobilizacao("Parcela"), 2) * ParcelasOk
            Set TblApropriadoOk = Nothing
            '****************************************************************************************************
            SQL = " INSERT INTO LivCiapMov (" + Chr(13)
            SQL = SQL + " Sequencia ," + Chr(13)
            SQL = SQL + " Registro ," + Chr(13)
            SQL = SQL + " Empresa ," + Chr(13)
            SQL = SQL + " Data ," + Chr(13)
            SQL = SQL + " Tipo ," + Chr(13)
            SQL = SQL + " Observacao ," + Chr(13)
            SQL = SQL + " Produto ," + Chr(13)
            SQL = SQL + " Parcela," + Chr(13)
            SQL = SQL + " Inicial," + Chr(13)
            SQL = SQL + " Debito," + Chr(13)
            SQL = SQL + " Credito," + Chr(13)
            SQL = SQL + " Final," + Chr(13)
            SQL = SQL + " Componente" + Chr(13)
            SQL = SQL + ")" + Chr(13)
            SQL = SQL + " VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(PFormat(PSqlMaxReg("LivCiapMov", "Sequencia") + 1, "##########")) + "," + Chr(13)  ' Sequencia
            SQL = SQL + MSqlStr(TblImobilizacao("Registro")) + "," + Chr(13)                                       ' Registro
            SQL = SQL + MSqlStr(TblImobilizacao("Empresa")) + "," + Chr(13)                                        ' Empresa
            SQL = SQL + MSqlDat(TblImobilizacao("DataEscrituracao")) + "," + Chr(13)                               ' Data
            SQL = SQL + MSqlStr("IM") + "," + Chr(13)                                                              ' Tipo
            Obs = ""
            If ValorApropriadoOk <> 0 Then
               Obs = "-VR.NÃO APROPRIADO R$ " + MTrim(PFormat(ValorApropriadoOk, "9999999#,##"))
            End If
            SQL = SQL + MSqlStr("APROPRIAÇÃO INICIAL" + Obs) + "," + Chr(13)                                       ' Observacao
            SQL = SQL + MSqlStr(TblImobilizacao("Produto")) + "," + Chr(13)                                        ' Produto
            SQL = SQL + MSqlNum(PFormat(ParcelasOk + 1, "##")) + "," + Chr(13)                                     ' Parcela
            SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                 ' Inicial
            Debito = Round((TblImobilizacao("ValorCredito") + TblImobilizacao("ValorCreditoSt") + TblImobilizacao("ValorCreditoCt") + TblImobilizacao("ValorCreditoDa") + TblImobilizacao("ValorIcmsDifal")) / TblImobilizacao("Parcela"), 2)
            SQL = SQL + MSqlNum(Debito) + "," + Chr(13)                                                            ' Debito
            Credito = (TblImobilizacao("ValorCredito") + TblImobilizacao("ValorCreditoSt") + TblImobilizacao("ValorCreditoCt") + TblImobilizacao("ValorCreditoDa") + TblImobilizacao("ValorIcmsDifal")) - ValorApropriadoOk
            SQL = SQL + MSqlNum(Credito) + "," + Chr(13)                                                           ' Credito
            SQL = SQL + MSqlNum(Credito - Debito) + "," + Chr(13)                                                  ' Final
            SQL = SQL + MSqlStr("0000000000") + ")"                                                                ' Componente
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************
            TblImobilizacao.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Set TblImobilizacao = Nothing
    Termometro.Visible = False
    If OptOpcao(99).Value = False Then
        MsgBox "Concluído com sucesso !!!", vbInformation, "Atenção !!!"
    End If
End Sub
Private Sub IA_Bens()
    Me.Caption = "IA-Imobilização de Bens em Formação": DoEvents
    '****************************************************************************************************
    SQL = "SELECT AprBemComp FROM LivCadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblLivCadEmpresa = AbreTabela.SqlSELECT(SQL)
    AprBemComp = MNull(TblLivCadEmpresa("AprBemComp"))
    Set TblLivCadEmpresa = Nothing
    '***************************************************************************************************************
    SQL = "DELETE LivCiapMov" + Chr(13)
    SQL = SQL + " WHERE Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data")))
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND Tipo = 'IA' "
    AbreTabela.SqlSELECT (SQL)
    '***************************************************************************************************************
    SQL = "SELECT * FROM LivCiapCaf" + Chr(13)
    SQL = SQL + " WHERE Registro IN (SELECT Registro FROM LivCiapComponente WHERE DataEscrituracao < = " + MSqlDat(MDataUlt(TblWorkEmp("Data"))) + ")" + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND Registro IN (SELECT Registro FROM CafBensFormacao WHERE Aquisicao " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + ")" + Chr(13)
    SQL = SQL + " AND Registro NOT IN (SELECT Registro FROM CafBens WHERE DataBaixa <" + MSqlDat(MDataPri(TblWorkEmp("Data"))) + ")" + Chr(13)
'   SQL = SQL + " AND Registro = '0200001-00'" + Chr(13)  '<<<---- TESTE
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Set TblImobilizacao = AbreTabela.SqlSELECT(SQL)
    If Not (TblImobilizacao.EOF) Then
        TblImobilizacao.MoveFirst
        While Not (TblImobilizacao.EOF)
            SQL = "SELECT * FROM LivCiapComponente " + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TblImobilizacao("Registro")) + Chr(13)
            SQL = SQL + " AND   DataEntrada " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
            SQL = SQL + " AND   Sequencia <> " + MSqlStr("0000000000")
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                    SQL = " INSERT INTO LivCiapMov (" + Chr(13)
                    SQL = SQL + " Sequencia ," + Chr(13)
                    SQL = SQL + " REGISTRO ," + Chr(13)
                    SQL = SQL + " EMPRESA ," + Chr(13)
                    SQL = SQL + " DATA ," + Chr(13)
                    SQL = SQL + " TIPO ," + Chr(13)
                    SQL = SQL + " OBSERVACAO ," + Chr(13)
                    SQL = SQL + " PRODUTO ," + Chr(13)
                    SQL = SQL + " PARCELA," + Chr(13)
                    SQL = SQL + " INICIAL," + Chr(13)
                    SQL = SQL + " DEBITO," + Chr(13)
                    SQL = SQL + " CREDITO," + Chr(13)
                    SQL = SQL + " FINAL," + Chr(13)
                    SQL = SQL + " COMPONENTE" + Chr(13)
                    SQL = SQL + ")" + Chr(13)
                    SQL = SQL + " VALUES (" + Chr(13)
                    SQL = SQL + MSqlStr(PFormat(PSqlMaxReg("LivCiapMov", "Sequencia") + 1, "##########")) + "," + Chr(13) ' Sequencia
                    SQL = SQL + MSqlStr(TblCons("Registro")) + "," + Chr(13)                              ' REGISTRO
                    SQL = SQL + MSqlStr(TblImobilizacao("Empresa")) + "," + Chr(13)                       ' EMPRESA
                    SQL = SQL + MSqlDat(TblCons("DataEntrada")) + "," + Chr(13)                           ' DATA
                    SQL = SQL + MSqlStr("IA") + "," + Chr(13)                                             ' TIPO
                    SQL = SQL + MSqlStr(TblImobilizacao("Observacao")) + "," + Chr(13)                    ' OBSERVACAO
                    SQL = SQL + MSqlStr(TblCons("Produto")) + "," + Chr(13)                               ' PRODUTO
                    SQL = SQL + MSqlNum("0") + "," + Chr(13)                                              ' PARCELA
                    SQL = SQL + MSqlNum("0") + "," + Chr(13)                                              ' INICIAL
                    Debito = 0
                    SQL = SQL + MSqlNum(Debito) + "," + Chr(13)                                           ' DEBITO
                    If AprBemComp = "C" Then
                       Credito = (TblCons("ValorCredito") + TblCons("ValorCreditoSt") + TblCons("ValorCreditoCt") + TblCons("ValorCreditoDa") + TblCons("ValorIcmsDifal"))
                    Else
                        Credito = 0
                    End If
                    SQL = SQL + MSqlNum(Credito) + "," + Chr(13)                                          ' CREDITO
                    SQL = SQL + MSqlNum(Credito - Debito) + "," + Chr(13)                                 ' FINAL
                    SQL = SQL + MSqlStr(TblCons("Sequencia")) + Chr(13)                                   ' COMPONENTE
                    SQL = SQL + ")" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
            TblImobilizacao.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Set TblImobilizacao = Nothing
    Termometro.Visible = False
    If OptOpcao(99).Value = False Then
        MsgBox "Concluído com sucesso !!!", vbInformation, "Atenção !!!"
    End If
End Sub
Private Sub SI_Bens()
    Me.Caption = "SI-Saldo Inicial de Bens (Movimento do Mês)": DoEvents
    '****************************************************************************************************
    SQL = "DELETE LivCiapMov" + Chr(13)
    SQL = SQL + " WHERE Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND Tipo = 'SI'"
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************************
    '********************************************************************************************************************************
    '********************************************************************************************************************************
    SQL = " SELECT Registro FROM LivCiapCafItem" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Registro IN (SELECT Registro FROM LivCiapMov" + Chr(13)
    SQL = SQL + "                    WHERE Tipo NOT IN ('BA')" + Chr(13)
    SQL = SQL + "                    AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                    AND   Componente = " + MSqlStr("0000000000") + Chr(13)
    SQL = SQL + "                    )" + Chr(13)
    SQL = SQL + " AND   Registro NOT IN (SELECT Registro FROM LivCiapMov" + Chr(13)
    SQL = SQL + "                        WHERE Tipo IN ('IM')" + Chr(13)
    SQL = SQL + "                        AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                        AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "                        AND   Componente = " + MSqlStr("0000000000") + Chr(13)
    SQL = SQL + "                       )" + Chr(13)
    SQL = SQL + " AND   Registro NOT IN (SELECT Registro FROM CafBens" + Chr(13)
    SQL = SQL + "                        WHERE DataBase " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "                        AND DataBase <> Aquisicao " + Chr(13)
    SQL = SQL + "                        AND DataBase <> " + MSqlDat("31/12/2099") + Chr(13)
    SQL = SQL + "                        AND Registro IN (SELECT Registro FROM LivCiapMov WHERE Tipo = 'IA')" + Chr(13)
    SQL = SQL + "                        AND EmFormacao IS NULL" + Chr(13)
    SQL = SQL + "                       )" + Chr(13)
    SQL = SQL + " AND   Registro NOT IN (SELECT Registro FROM CafBens WHERE DataBaixa <" + MSqlDat(MDataPri(TblWorkEmp("Data"))) + ")" + Chr(13)
    SQL = SQL + " AND   Registro NOT IN (SELECT Registro FROM CafBens WHERE CiapFinal <" + MSqlDat(MDataPri(TblWorkEmp("Data"))) + ")" + Chr(13)
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Set TblConsCiapMov = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsCiapMov.EOF) Then
        TblConsCiapMov.MoveFirst
        While Not (TblConsCiapMov.EOF)
            SQL = " SELECT * FROM LivCiapMov" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsCiapMov("Registro")) + Chr(13)
            SQL = SQL + " AND   Componente = " + MSqlStr("0000000000") + Chr(13)
            SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Sequencia IN (SELECT MAX(Sequencia) FROM LivCiapMov" + Chr(13)
            SQL = SQL + "                     WHERE Registro = " + MSqlStr(TblConsCiapMov("Registro")) + Chr(13)
            SQL = SQL + "                     AND   Componente = " + MSqlStr("0000000000") + Chr(13)
            SQL = SQL + "                     AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "                     )"
            Set TblConsBase = AbreTabela.SqlSELECT(SQL)
            '****************************************************************************************************
            SQL = " SELECT * FROM LivCiapCaf" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsCiapMov("Registro"))
            Set TblConsCiapCaf = AbreTabela.SqlSELECT(SQL)
            Parcela = TblConsCiapCaf("Parcela")
            ValorCredito = (Mval(TblConsCiapCaf("ValorCredito")) + Mval(TblConsCiapCaf("ValorCreditoSt")) + Mval(TblConsCiapCaf("ValorCreditoCt")) + Mval(TblConsCiapCaf("ValorCreditoDa")) + Mval(TblConsCiapCaf("ValorIcmsDifal")))                                                         ' Valor Credito
            Set TblConsCiapCaf = Nothing
            '****************************************************************************************************
            SQL = " INSERT INTO LivCiapMov (" + Chr(13)
            SQL = SQL + " Sequencia ," + Chr(13)
            SQL = SQL + " Registro ," + Chr(13)
            SQL = SQL + " Empresa ," + Chr(13)
            SQL = SQL + " Data ," + Chr(13)
            SQL = SQL + " Tipo ," + Chr(13)
            SQL = SQL + " Observacao ," + Chr(13)
            SQL = SQL + " Produto ," + Chr(13)
            SQL = SQL + " Parcela," + Chr(13)
            SQL = SQL + " Inicial," + Chr(13)
            SQL = SQL + " Debito," + Chr(13)
            SQL = SQL + " Credito," + Chr(13)
            SQL = SQL + " Final," + Chr(13)
            SQL = SQL + " Componente" + Chr(13)
            SQL = SQL + ")" + Chr(13)
            SQL = SQL + " VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(PFormat(PSqlMaxReg("LivCiapMov", "Sequencia") + 1, "##########")) + "," + Chr(13)  ' Sequencia
            SQL = SQL + MSqlStr(TblConsCiapMov("Registro")) + "," + Chr(13)                                        ' Registro
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                                             ' Empresa
            SQL = SQL + MSqlDat(MDataPri(TblWorkEmp("Data"))) + "," + Chr(13)                                      ' Data
            SQL = SQL + MSqlStr("SI") + "," + Chr(13)                                                              ' Tipo
            SQL = SQL + MSqlStr("APROPRIAÇÃO DO MÊS") + "," + Chr(13)                                              ' Observacao
            SQL = SQL + MSqlStr(TblConsBase("Produto")) + "," + Chr(13)                                            ' Produto
            SQL = SQL + MSqlNum(TblConsBase("Parcela") + 1) + "," + Chr(13)                                        ' Parcela
            Inicial = TblConsBase("Final")
            SQL = SQL + MSqlNum(Inicial) + "," + Chr(13)                                                           ' Inicial
            Debito = Round((ValorCredito / Parcela), 2)
            SQL = SQL + MSqlNum(Debito) + "," + Chr(13)                                                            ' Debito
            Credito = 0
            SQL = SQL + MSqlNum(Credito) + "," + Chr(13)                                                           ' Credito
            SQL = SQL + MSqlNum(Inicial + Credito - Debito) + "," + Chr(13)                                        ' Final
            SQL = SQL + MSqlStr("0000000000") + ")"                                                                ' Componente
            AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************
            Set TblConsBase = Nothing
            Set TblConsCiapCaf = Nothing
            TblConsCiapMov.MoveNext
        Wend
    End If
    Set TblConsCiapMov = Nothing
    Termometro.Visible = False
    If OptOpcao(99).Value = False Then
        MsgBox "Concluído com sucesso !!!", vbInformation, "Atenção !!!"
    End If
End Sub
Private Sub CI_Conclusao()
    Me.Caption = "CI-Conclusão Imobilizado": DoEvents
    '****************************************************************************************************
    SQL = "DELETE LivCiapMov" + Chr(13)
    SQL = SQL + " WHERE Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND Tipo = 'CI' "
    AbreTabela.SqlSELECT (SQL)
    '***************************************************************************************************************
    SQL = "SELECT * FROM CafBens" + Chr(13)
    SQL = SQL + " WHERE DataBase " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data")))
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataBase <> Aquisicao " + Chr(13)
    SQL = SQL + " AND   DataBase <> " + MSqlDat("31/12/2099") + Chr(13)
    SQL = SQL + " AND   Registro IN (SELECT Registro FROM LivCiapMov WHERE Tipo = 'IA')" + Chr(13)
    SQL = SQL + " AND   EmFormacao IS NULL" + Chr(13)
    SQL = SQL + " AND   Registro NOT IN (SELECT Registro FROM CafBens WHERE DataBaixa <" + MSqlDat(MDataPri(TblWorkEmp("Data"))) + ")" + Chr(13)
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Set TblConclusao = AbreTabela.SqlSELECT(SQL)
    If Not (TblConclusao.EOF) Then
        TblConclusao.MoveFirst
        While Not (TblConclusao.EOF)
            SQL = "SELECT  " + Chr(13)
            SQL = SQL + " SUM(ValorCredito) AS ValorCredito," + Chr(13)
            SQL = SQL + " SUM(ValorCreditoSt) AS ValorCreditoSt," + Chr(13)
            SQL = SQL + " SUM(ValorCreditoCt) AS ValorCreditoCt," + Chr(13)
            SQL = SQL + " SUM(ValorCreditoDa) AS ValorCreditoDa," + Chr(13)
            SQL = SQL + " SUM(ValorIcmsDifal) AS ValorIcmsDifal" + Chr(13)
            SQL = SQL + " FROM LivCiapComponente " + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TblConclusao("Registro")) + Chr(13)
            SQL = SQL + " AND   Sequencia <> " + MSqlStr("0000000000")
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            ValorCredito = TblCons("ValorCredito") + TblCons("ValorCreditoSt") + TblCons("ValorCreditoCt") + TblCons("ValorCreditoDa") + TblCons("ValorIcmsDifal")
            Set TblCons = Nothing
            SQL = "SELECT * FROM LivCiapCaf " + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TblConclusao("Registro"))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            SQL = " INSERT INTO LivCiapMov (" + Chr(13)
            SQL = SQL + " Sequencia ," + Chr(13)
            SQL = SQL + " Registro ," + Chr(13)
            SQL = SQL + " Empresa ," + Chr(13)
            SQL = SQL + " Data ," + Chr(13)
            SQL = SQL + " Tipo ," + Chr(13)
            SQL = SQL + " Observacao ," + Chr(13)
            SQL = SQL + " Produto ," + Chr(13)
            SQL = SQL + " Parcela," + Chr(13)
            SQL = SQL + " Inicial," + Chr(13)
            SQL = SQL + " Debito," + Chr(13)
            SQL = SQL + " Credito," + Chr(13)
            SQL = SQL + " Final," + Chr(13)
            SQL = SQL + " Componente" + Chr(13)
            SQL = SQL + ")" + Chr(13)
            SQL = SQL + " VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(PFormat(PSqlMaxReg("LivCiapMov", "Sequencia") + 1, "##########")) + "," + Chr(13) ' Sequencia
            SQL = SQL + MSqlStr(TblCons("Registro")) + "," + Chr(13)                                              ' Registro
            SQL = SQL + MSqlStr(TblCons("Empresa")) + "," + Chr(13)                                               ' Empresa
            SQL = SQL + MSqlDat(TblConclusao("DataBase")) + "," + Chr(13)                                         ' Data
            SQL = SQL + MSqlStr("CI") + "," + Chr(13)                                                             ' Tipo
            SQL = SQL + MSqlStr(TblCons("Observacao")) + "," + Chr(13)                                            ' Observacao
            SQL = SQL + MSqlStr(TblConclusao("Produto")) + "," + Chr(13)                                          ' Produto
            SQL = SQL + MSqlNum("01") + "," + Chr(13)                                                             ' Parcela
            SQL = SQL + MSqlNum("0") + "," + Chr(13)                                                              ' Inicial
            Debito = ValorCredito / TblCons("Parcela")
            SQL = SQL + MSqlNum(Debito) + "," + Chr(13)                                                           ' Debito
            Credito = ValorCredito
            SQL = SQL + MSqlNum(Credito) + "," + Chr(13)                                                          ' Credito
            SQL = SQL + MSqlNum(Credito - Debito) + "," + Chr(13)                                                 ' Final
            SQL = SQL + MSqlStr("0000000000") + Chr(13)                                                           ' Componente
            SQL = SQL + ")" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            TblConclusao.MoveNext
        Wend
    End If
    Set TblConclusao = Nothing
    Set TblCons = Nothing
    Termometro.Visible = False
    If OptOpcao(99).Value = False Then
        MsgBox "Concluído com sucesso !!!", vbInformation, "Atenção !!!"
    End If
End Sub
Private Sub BA_Baixa()
    Me.Caption = "BA-Baixa de Bens": DoEvents
    '****************************************************************************************************
    SQL = "DELETE LivCiapMov" + Chr(13)
    SQL = SQL + " WHERE Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND Tipo = 'BA' "
    AbreTabela.SqlSELECT (SQL)
    '***************************************************************************************************************
    SQL = " SELECT * FROM CafBens" + Chr(13)
    SQL = SQL + " WHERE DataBaixa " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   Registro IN (SELECT Registro FROM LivCiapMov" + Chr(13)
    SQL = SQL + "                    WHERE Tipo = 'SI'" + Chr(13)
    SQL = SQL + "                    AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "                    AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                    )" + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   EmFormacao IS NULL" + Chr(13)
    SQL = SQL + " AND   BaixaMotivo = '3'"
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Set TblCafBens = AbreTabela.SqlSELECT(SQL)
    If Not (TblCafBens.EOF) Then
        TblCafBens.MoveFirst
        While Not (TblCafBens.EOF)
            SQL = " SELECT * FROM LivCiapMov" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TblCafBens("Registro")) + Chr(13)
            SQL = SQL + " AND   Componente = " + MSqlStr("0000000000") + Chr(13)
            SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Sequencia IN (SELECT MAX(Sequencia) FROM LivCiapMov" + Chr(13)
            SQL = SQL + "                     WHERE Registro = " + MSqlStr(TblCafBens("Registro")) + Chr(13)
            SQL = SQL + "                     AND   Componente = " + MSqlStr("0000000000") + Chr(13)
            SQL = SQL + "                     AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "                     )"
            Set TblConsBase = AbreTabela.SqlSELECT(SQL)
            '****************************************************************************************************
            SQL = " INSERT INTO LivCiapMov (" + Chr(13)
            SQL = SQL + " Sequencia ," + Chr(13)
            SQL = SQL + " Registro ," + Chr(13)
            SQL = SQL + " Empresa ," + Chr(13)
            SQL = SQL + " Data ," + Chr(13)
            SQL = SQL + " Tipo ," + Chr(13)
            SQL = SQL + " Observacao ," + Chr(13)
            SQL = SQL + " Produto ," + Chr(13)
            SQL = SQL + " Parcela," + Chr(13)
            SQL = SQL + " Inicial," + Chr(13)
            SQL = SQL + " Debito," + Chr(13)
            SQL = SQL + " Credito," + Chr(13)
            SQL = SQL + " Final," + Chr(13)
            SQL = SQL + " Componente" + Chr(13)
            SQL = SQL + ")" + Chr(13)
            SQL = SQL + " VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(PFormat(PSqlMaxReg("LivCiapMov", "Sequencia") + 1, "##########")) + "," + Chr(13)  ' Sequencia
            SQL = SQL + MSqlStr(TblCafBens("Registro")) + "," + Chr(13)                                            ' Registro
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                                             ' Empresa
            SQL = SQL + MSqlDat(TblCafBens("DataBaixa")) + "," + Chr(13)                                           ' Data
            SQL = SQL + MSqlStr("BA") + "," + Chr(13)                                                              ' Tipo
            SQL = SQL + MSqlStr("BAIXA DE BENS") + "," + Chr(13)                                                   ' Observacao
            SQL = SQL + MSqlStr(TblConsBase("Produto")) + "," + Chr(13)                                            ' Produto
            SQL = SQL + MSqlNum("00") + "," + Chr(13)                                                              ' Parcela
            Inicial = TblConsBase("Final")
            SQL = SQL + MSqlNum(Inicial) + "," + Chr(13)                                                           ' Inicial
            Debito = 0
            SQL = SQL + MSqlNum(Debito) + "," + Chr(13)                                                            ' Debito
            Credito = 0
            SQL = SQL + MSqlNum(Credito) + "," + Chr(13)                                                           ' Credito
            SQL = SQL + MSqlNum(Inicial + Credito - Debito) + "," + Chr(13)                                        ' Final
            SQL = SQL + MSqlStr("0000000000") + ")"                                                                ' Componente
            If Abs(Inicial) + Abs(Debito) + Abs(Credito) >= 0.1 Then AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************
            Set TblConsBase = Nothing
            TblCafBens.MoveNext
        Wend
    End If
    Set TblCafBens = Nothing
    Termometro.Visible = False
    If OptOpcao(99).Value = False Then
        MsgBox "Concluído com sucesso !!!", vbInformation, "Atenção !!!"
    End If
End Sub
Private Sub AT_Alienacao()
    Me.Caption = "AT-Alienação e Transferência": DoEvents
    '****************************************************************************************************
    SQL = "DELETE LivCiapMov" + Chr(13)
    SQL = SQL + " WHERE Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND Tipo = 'AT' "
    AbreTabela.SqlSELECT (SQL)
    '***************************************************************************************************************
    SQL = " SELECT * FROM CafBens" + Chr(13)
    SQL = SQL + " WHERE DataBaixa " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   Registro IN (SELECT Registro FROM LivCiapMov" + Chr(13)
    SQL = SQL + "                    WHERE Tipo = 'SI'" + Chr(13)
    SQL = SQL + "                    AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "                    AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                    )" + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   EmFormacao IS NULL" + Chr(13)
    SQL = SQL + " AND   BaixaMotivo = '1'"
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Set TblCafBens = AbreTabela.SqlSELECT(SQL)
    If Not (TblCafBens.EOF) Then
        TblCafBens.MoveFirst
        While Not (TblCafBens.EOF)
            SQL = " SELECT * FROM LivCiapMov" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TblCafBens("Registro")) + Chr(13)
            SQL = SQL + " AND   Componente = " + MSqlStr("0000000000") + Chr(13)
            SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Sequencia IN (SELECT MAX(Sequencia) FROM LivCiapMov" + Chr(13)
            SQL = SQL + "                     WHERE Registro = " + MSqlStr(TblCafBens("Registro")) + Chr(13)
            SQL = SQL + "                     AND   Componente = " + MSqlStr("0000000000") + Chr(13)
            SQL = SQL + "                     AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "                     )"
            Set TblConsBase = AbreTabela.SqlSELECT(SQL)
            '****************************************************************************************************
            SQL = " INSERT INTO LivCiapMov (" + Chr(13)
            SQL = SQL + " Sequencia ," + Chr(13)
            SQL = SQL + " Registro ," + Chr(13)
            SQL = SQL + " Empresa ," + Chr(13)
            SQL = SQL + " Data ," + Chr(13)
            SQL = SQL + " Tipo ," + Chr(13)
            SQL = SQL + " Observacao ," + Chr(13)
            SQL = SQL + " Produto ," + Chr(13)
            SQL = SQL + " Parcela," + Chr(13)
            SQL = SQL + " Inicial," + Chr(13)
            SQL = SQL + " Debito," + Chr(13)
            SQL = SQL + " Credito," + Chr(13)
            SQL = SQL + " Final," + Chr(13)
            SQL = SQL + " Componente" + Chr(13)
            SQL = SQL + ")" + Chr(13)
            SQL = SQL + " VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(PFormat(PSqlMaxReg("LivCiapMov", "Sequencia") + 1, "##########")) + "," + Chr(13)  ' Sequencia
            SQL = SQL + MSqlStr(TblCafBens("Registro")) + "," + Chr(13)                                            ' Registro
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                                             ' Empresa
            SQL = SQL + MSqlDat(TblCafBens("DataBaixa")) + "," + Chr(13)                                           ' Data
            SQL = SQL + MSqlStr("AT") + "," + Chr(13)                                                              ' Tipo
            SQL = SQL + MSqlStr("ALIENAÇÂO") + "," + Chr(13)                                                       ' Observacao
            SQL = SQL + MSqlStr(TblConsBase("Produto")) + "," + Chr(13)                                            ' Produto
            SQL = SQL + MSqlNum("00") + "," + Chr(13)                                                              ' Parcela
            Inicial = TblConsBase("Final")
            SQL = SQL + MSqlNum(Inicial) + "," + Chr(13)                                                           ' Inicial
            Debito = 0
            SQL = SQL + MSqlNum(Debito) + "," + Chr(13)                                                            ' Debito
            Credito = 0
            SQL = SQL + MSqlNum(Credito) + "," + Chr(13)                                                           ' Credito
            SQL = SQL + MSqlNum(Inicial + Credito - Debito) + "," + Chr(13)                                        ' Final
            SQL = SQL + MSqlStr("0000000000") + ")"                                                                ' Componente
            If Abs(Inicial) + Abs(Debito) + Abs(Credito) >= 0.1 Then AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************
            Set TblConsBase = Nothing
            TblCafBens.MoveNext
        Wend
    End If
    Set TblCafBens = Nothing
    Termometro.Visible = False
    If OptOpcao(99).Value = False Then
        MsgBox "Concluído com sucesso !!!", vbInformation, "Atenção !!!"
    End If
End Sub
Private Sub PE_Perecimento()
    Me.Caption = "PE-Perecimento,Extravio ou Deterioração ": DoEvents
    '****************************************************************************************************
    SQL = "DELETE LivCiapMov" + Chr(13)
    SQL = SQL + " WHERE Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND Tipo = 'PE' "
    AbreTabela.SqlSELECT (SQL)
    '***************************************************************************************************************
    SQL = " SELECT * FROM CafBens" + Chr(13)
    SQL = SQL + " WHERE DataBaixa " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   Registro IN (SELECT Registro FROM LivCiapMov" + Chr(13)
    SQL = SQL + "                    WHERE Tipo = 'SI'" + Chr(13)
    SQL = SQL + "                    AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "                    AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                    )" + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   EmFormacao IS NULL" + Chr(13)
    SQL = SQL + " AND   BaixaMotivo = '2'"
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Set TblCafBens = AbreTabela.SqlSELECT(SQL)
    If Not (TblCafBens.EOF) Then
        TblCafBens.MoveFirst
        While Not (TblCafBens.EOF)
            SQL = " SELECT * FROM LivCiapMov" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TblCafBens("Registro")) + Chr(13)
            SQL = SQL + " AND   Componente = " + MSqlStr("0000000000") + Chr(13)
            SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Sequencia IN (SELECT MAX(Sequencia) FROM LivCiapMov" + Chr(13)
            SQL = SQL + "                     WHERE Registro = " + MSqlStr(TblCafBens("Registro")) + Chr(13)
            SQL = SQL + "                     AND   Componente = " + MSqlStr("0000000000") + Chr(13)
            SQL = SQL + "                     AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "                     )"
            Set TblConsBase = AbreTabela.SqlSELECT(SQL)
            '****************************************************************************************************
            SQL = " INSERT INTO LivCiapMov (" + Chr(13)
            SQL = SQL + " Sequencia ," + Chr(13)
            SQL = SQL + " Registro ," + Chr(13)
            SQL = SQL + " Empresa ," + Chr(13)
            SQL = SQL + " Data ," + Chr(13)
            SQL = SQL + " Tipo ," + Chr(13)
            SQL = SQL + " Observacao ," + Chr(13)
            SQL = SQL + " Produto ," + Chr(13)
            SQL = SQL + " Parcela," + Chr(13)
            SQL = SQL + " Inicial," + Chr(13)
            SQL = SQL + " Debito," + Chr(13)
            SQL = SQL + " Credito," + Chr(13)
            SQL = SQL + " Final," + Chr(13)
            SQL = SQL + " Componente" + Chr(13)
            SQL = SQL + ")" + Chr(13)
            SQL = SQL + " VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(PFormat(PSqlMaxReg("LivCiapMov", "Sequencia") + 1, "##########")) + "," + Chr(13)  ' Sequencia
            SQL = SQL + MSqlStr(TblCafBens("Registro")) + "," + Chr(13)                                            ' Registro
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                                             ' Empresa
            SQL = SQL + MSqlDat(TblCafBens("DataBaixa")) + "," + Chr(13)                                           ' Data
            SQL = SQL + MSqlStr("PE") + "," + Chr(13)                                                              ' Tipo
            SQL = SQL + MSqlStr("PERECIMENTO") + "," + Chr(13)                                                     ' Observacao
            SQL = SQL + MSqlStr(TblConsBase("Produto")) + "," + Chr(13)                                            ' Produto
            SQL = SQL + MSqlNum("00") + "," + Chr(13)                                                              ' Parcela
            Inicial = TblConsBase("Final")
            SQL = SQL + MSqlNum(Inicial) + "," + Chr(13)                                                           ' Inicial
            Debito = 0
            SQL = SQL + MSqlNum(Debito) + "," + Chr(13)                                                            ' Debito
            Credito = 0
            SQL = SQL + MSqlNum(Credito) + "," + Chr(13)                                                           ' Credito
            SQL = SQL + MSqlNum(Inicial + Credito - Debito) + "," + Chr(13)                                        ' Final
            SQL = SQL + MSqlStr("0000000000") + ")"                                                                ' Componente
            If Abs(Inicial) + Abs(Debito) + Abs(Credito) >= 0.1 Then AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************
            Set TblConsBase = Nothing
            TblCafBens.MoveNext
        Wend
    End If
    Set TblCafBens = Nothing
    Termometro.Visible = False
    If OptOpcao(99).Value = False Then
        MsgBox "Concluído com sucesso !!!", vbInformation, "Atenção !!!"
    End If
End Sub
Private Sub OT_Outras()
    Me.Caption = "OT-Outras Saídas do Imobilizado ": DoEvents
    '****************************************************************************************************
    SQL = "DELETE LivCiapMov" + Chr(13)
    SQL = SQL + " WHERE Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND Tipo = 'OT' "
    AbreTabela.SqlSELECT (SQL)
    '***************************************************************************************************************
    SQL = " SELECT * FROM CafBens" + Chr(13)
    SQL = SQL + " WHERE DataBaixa " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + " AND   Registro IN (SELECT Registro FROM LivCiapMov" + Chr(13)
    SQL = SQL + "                    WHERE Tipo = 'SI'" + Chr(13)
    SQL = SQL + "                    AND   Data " + MSqlDatBt(MDataPri(TblWorkEmp("Data")), MDataUlt(TblWorkEmp("Data"))) + Chr(13)
    SQL = SQL + "                    AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                    )" + Chr(13)
    SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   EmFormacao IS NULL" + Chr(13)
    SQL = SQL + " AND   BaixaMotivo = '4'"
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Set TblCafBens = AbreTabela.SqlSELECT(SQL)
    If Not (TblCafBens.EOF) Then
        TblCafBens.MoveFirst
        While Not (TblCafBens.EOF)
            SQL = " SELECT * FROM LivCiapMov" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(TblCafBens("Registro")) + Chr(13)
            SQL = SQL + " AND   Componente = " + MSqlStr("0000000000") + Chr(13)
            SQL = SQL + " AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Sequencia IN (SELECT MAX(Sequencia) FROM LivCiapMov" + Chr(13)
            SQL = SQL + "                     WHERE Registro = " + MSqlStr(TblCafBens("Registro")) + Chr(13)
            SQL = SQL + "                     AND   Componente = " + MSqlStr("0000000000") + Chr(13)
            SQL = SQL + "                     AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "                     )"
            Set TblConsBase = AbreTabela.SqlSELECT(SQL)
            '****************************************************************************************************
            SQL = " INSERT INTO LivCiapMov (" + Chr(13)
            SQL = SQL + " Sequencia ," + Chr(13)
            SQL = SQL + " Registro ," + Chr(13)
            SQL = SQL + " Empresa ," + Chr(13)
            SQL = SQL + " Data ," + Chr(13)
            SQL = SQL + " Tipo ," + Chr(13)
            SQL = SQL + " Observacao ," + Chr(13)
            SQL = SQL + " Produto ," + Chr(13)
            SQL = SQL + " Parcela," + Chr(13)
            SQL = SQL + " Inicial," + Chr(13)
            SQL = SQL + " Debito," + Chr(13)
            SQL = SQL + " Credito," + Chr(13)
            SQL = SQL + " Final," + Chr(13)
            SQL = SQL + " Componente" + Chr(13)
            SQL = SQL + ")" + Chr(13)
            SQL = SQL + " VALUES (" + Chr(13)
            SQL = SQL + MSqlStr(PFormat(PSqlMaxReg("LivCiapMov", "Sequencia") + 1, "##########")) + "," + Chr(13)  ' Sequencia
            SQL = SQL + MSqlStr(TblCafBens("Registro")) + "," + Chr(13)                                            ' Registro
            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)                                             ' Empresa
            SQL = SQL + MSqlDat(TblCafBens("DataBaixa")) + "," + Chr(13)                                           ' Data
            SQL = SQL + MSqlStr("OT") + "," + Chr(13)                                                              ' Tipo
            SQL = SQL + MSqlStr("OUTRAS BAIXAS") + "," + Chr(13)                                                   ' Observacao
            SQL = SQL + MSqlStr(TblConsBase("Produto")) + "," + Chr(13)                                            ' Produto
            SQL = SQL + MSqlNum("00") + "," + Chr(13)                                                              ' Parcela
            Inicial = TblConsBase("Final")
            SQL = SQL + MSqlNum(Inicial) + "," + Chr(13)                                                           ' Inicial
            Debito = 0
            SQL = SQL + MSqlNum(Debito) + "," + Chr(13)                                                            ' Debito
            Credito = 0
            SQL = SQL + MSqlNum(Credito) + "," + Chr(13)                                                           ' Credito
            SQL = SQL + MSqlNum(Inicial + Credito - Debito) + "," + Chr(13)                                        ' Final
            SQL = SQL + MSqlStr("0000000000") + ")"                                                                ' Componente
            If Abs(Inicial) + Abs(Debito) + Abs(Credito) >= 0.1 Then AbreTabela.SqlSELECT (SQL)
            '****************************************************************************************************
            Set TblConsBase = Nothing
            TblCafBens.MoveNext
        Wend
    End If
    Set TblCafBens = Nothing
    Termometro.Visible = False
    If OptOpcao(99).Value = False Then
        MsgBox "Concluído com sucesso !!!", vbInformation, "Atenção !!!"
    End If
End Sub
Private Sub CmdCancel_Click()
    FrmLivCiapCaf.Show
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub



