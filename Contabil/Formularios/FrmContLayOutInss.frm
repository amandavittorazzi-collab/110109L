VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmContLayOutInss 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "INSS/DIRAR N.21 - I.Norm.Inss/Dc-87 (27/03/03)-SINCO ARQ.CONT-V:1.06"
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
   Icon            =   "FrmContLayOutInss.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   11355
      _Version        =   65536
      _ExtentX        =   20029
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
         Left            =   7320
         TabIndex        =   32
         Top             =   5210
         Width           =   385
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   285
         Left            =   2900
         Top             =   5940
         Visible         =   0   'False
         Width           =   5600
         _ExtentX        =   9869
         _ExtentY        =   503
         ForeColor       =   8454143
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   255
         Picture         =   "FrmContLayOutInss.frx":08CA
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
      Begin VB.TextBox TxtArqTexto 
         Height          =   315
         Left            =   2910
         TabIndex        =   27
         Top             =   5190
         Width           =   4275
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Cancelar"
         Height          =   750
         Left            =   8700
         Picture         =   "FrmContLayOutInss.frx":08E6
         Style           =   1  'Graphical
         TabIndex        =   29
         Top             =   5550
         Width           =   2000
      End
      Begin VB.CommandButton CmdOk 
         Caption         =   "&OK"
         Height          =   750
         Left            =   800
         Picture         =   "FrmContLayOutInss.frx":11B0
         Style           =   1  'Graphical
         TabIndex        =   28
         Top             =   5550
         Width           =   2000
      End
      Begin Threed.SSFrame FraCod 
         Height          =   4950
         Left            =   690
         TabIndex        =   1
         Top             =   180
         Width           =   10005
         _Version        =   65536
         _ExtentX        =   17648
         _ExtentY        =   8731
         _StockProps     =   14
         ForeColor       =   -2147483632
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.CheckBox ChkTipo 
            Caption         =   "4.9.6 - Proventos e Descontos"
            ForeColor       =   &H80000010&
            Height          =   225
            Index           =   9496
            Left            =   5100
            TabIndex        =   25
            Top             =   4300
            Width           =   4600
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "4.9.5 - Mercadorias e Serviços"
            ForeColor       =   &H80000010&
            Height          =   225
            Index           =   495
            Left            =   5100
            TabIndex        =   24
            Top             =   4000
            Width           =   4600
         End
         Begin VB.CheckBox Check1 
            Caption         =   "4.9.4 - Natureza da Operação"
            ForeColor       =   &H80000010&
            Height          =   225
            Index           =   494
            Left            =   5100
            TabIndex        =   23
            Top             =   3700
            Width           =   4600
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "4.9.3 - Centro de Custo/Despesa"
            Height          =   225
            Index           =   493
            Left            =   5100
            TabIndex        =   22
            Top             =   3400
            Width           =   4600
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "4.9.2 - Plano de Contas"
            Height          =   225
            Index           =   492
            Left            =   5100
            TabIndex        =   21
            Top             =   3100
            Width           =   4600
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "4.9.1 - Pessoas Físicas e Juridicas"
            ForeColor       =   &H80000010&
            Height          =   225
            Index           =   491
            Left            =   5100
            TabIndex        =   20
            Top             =   2800
            Width           =   4600
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "4.8.2 - Arquivo de Cadastro de Empregados"
            ForeColor       =   &H80000010&
            Height          =   225
            Index           =   482
            Left            =   5100
            TabIndex        =   19
            Top             =   2500
            Width           =   4600
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "4.8.1 - Folha de Pagamento"
            ForeColor       =   &H80000010&
            Height          =   225
            Index           =   481
            Left            =   5100
            TabIndex        =   18
            Top             =   2200
            Width           =   4600
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "4.7.1 - Cadastro de Bens (Patrimônio)"
            ForeColor       =   &H80000010&
            Height          =   225
            Index           =   471
            Left            =   5100
            TabIndex        =   17
            Top             =   1900
            Width           =   4600
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "4.6.1 - Insumos Relacionados"
            ForeColor       =   &H80000010&
            Height          =   225
            Index           =   461
            Left            =   5100
            TabIndex        =   16
            Top             =   1600
            Width           =   4600
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "4.5.2 - Registro de Inventário"
            ForeColor       =   &H80000010&
            Height          =   225
            Index           =   452
            Left            =   5100
            TabIndex        =   15
            Top             =   1300
            Width           =   4600
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "4.5.1 - Controle de Estoque"
            ForeColor       =   &H80000010&
            Height          =   225
            Index           =   451
            Left            =   5100
            TabIndex        =   14
            Top             =   1000
            Width           =   4600
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "4.4.2 - Importação"
            ForeColor       =   &H80000010&
            Height          =   225
            Index           =   442
            Left            =   150
            TabIndex        =   13
            Top             =   4300
            Width           =   4600
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "4.4.1 - Exportação"
            ForeColor       =   &H80000010&
            Height          =   225
            Index           =   441
            Left            =   150
            TabIndex        =   12
            Top             =   4000
            Width           =   4600
         End
         Begin VB.CheckBox ChkTipoChkTipo 
            Caption         =   "4.3.7 - Notas Fiscais de Serviço Emitidas por Terceiros"
            ForeColor       =   &H80000010&
            Height          =   225
            Index           =   437
            Left            =   150
            TabIndex        =   11
            Top             =   3700
            Width           =   4600
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "4.3.6 - Itens de Notas Fiscais de Serviço Emitidas pela PJ"
            ForeColor       =   &H80000010&
            Height          =   225
            Index           =   436
            Left            =   150
            TabIndex        =   10
            Top             =   3400
            Width           =   4600
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "4.3.5 - Notas Fiscais de Serviço Emitidas pela PJ"
            ForeColor       =   &H80000010&
            Height          =   225
            Index           =   435
            Left            =   150
            TabIndex        =   9
            Top             =   3100
            Width           =   4600
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "4.3.4 - Itens de Mercadorias/Serviços Terceiros (Entradas)"
            ForeColor       =   &H80000010&
            Height          =   225
            Index           =   434
            Left            =   150
            TabIndex        =   8
            Top             =   2800
            Width           =   4600
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "4.3.3 - Mercadorias/Serviços Terceiros (Entradas)"
            ForeColor       =   &H80000010&
            Height          =   225
            Index           =   433
            Left            =   150
            TabIndex        =   7
            Top             =   2500
            Width           =   4600
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "4.3.2 - Serviços (Entradas/Saídas)"
            ForeColor       =   &H80000010&
            Height          =   225
            Index           =   432
            Left            =   150
            TabIndex        =   6
            Top             =   2200
            Width           =   4600
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "4.3.1 - Mercadorias (Entradas/Saídas)"
            ForeColor       =   &H80000010&
            Height          =   225
            Index           =   431
            Left            =   150
            TabIndex        =   5
            Top             =   1900
            Width           =   4600
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "4.2.1 - Fornecedores / Clientes"
            ForeColor       =   &H80000010&
            Height          =   225
            Index           =   421
            Left            =   150
            TabIndex        =   4
            Top             =   1600
            Width           =   4600
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "4.1.2 - Saldos Mensais Contábeis"
            Height          =   225
            Index           =   412
            Left            =   150
            TabIndex        =   3
            Top             =   1300
            Width           =   4600
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "4.1.1 - Lançamentos Contábeis"
            Height          =   225
            Index           =   411
            Left            =   150
            TabIndex        =   2
            Top             =   1000
            Width           =   4600
         End
      End
      Begin VB.Label LblPeriodo 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "DE 01/01/2000 A 31/12/2000"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000080&
         Height          =   240
         Left            =   7830
         TabIndex        =   31
         Top             =   5250
         Width           =   2490
      End
      Begin VB.Label LblArquivo 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2910
         TabIndex        =   30
         Top             =   5600
         Visible         =   0   'False
         Width           =   5600
      End
      Begin VB.Label LblArqTexto 
         AutoSize        =   -1  'True
         Caption         =   "Caminho do Arquivo  :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Left            =   720
         TabIndex        =   26
         Top             =   5190
         Width           =   2130
      End
   End
End
Attribute VB_Name = "FrmContLayOutInss"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    LblPeriodo.Caption = "DE 01/01/" + Format(TblWorkEmp("DATA"), "YYYY") + " A " + Format(TblWorkEmp("DATA"), "DD/MM/YYYY")
    Me.Show
    TxtArqTexto = "F:\IN86"
    CaminhoGeraTxt = "IN86"
End Sub
Private Sub ChkTipo_Click(Index As Integer)
    If Index = 411 Then
       ChkTipo(492).Value = 1
       ChkTipo(493).Value = 1
    End If
End Sub
Private Sub CmdOK_Click()
    Screen.MousePointer = vbHourglass
    '************************************************************************************************
    Me.Hide
    Msg = MsgBox("Deseja gerar os arquivos de 01/01/" + Format(TblWorkEmp("Data"), "YYYY") + " até " + Format(TblWorkEmp("Data"), "dd/mm/YYYY") + " ?", vbExclamation + vbYesNo, "Atenção")
    Me.Show: DoEvents
    '************************************************************************************************
    If Msg = vbYes Then
        If ChkTipo(411).Value = 1 Then
            '****************************************************************************************
            ArqTxt = TxtArqTexto + "_411.TXT"
            Open ArqTxt For Output As #1
            '****************************************************************************************
            LblArquivo.Visible = True
            LblArquivo.Caption = " ANALISANDO " + ArqTxt: DoEvents
            '****************************************************************************************
            SQL = " SELECT" + Chr(13)
            SQL = SQL + " L.Data AS Data," + Chr(13)
            SQL = SQL + " D.Classificacao AS Debite," + Chr(13)
            SQL = SQL + " C.Classificacao AS Credite," + Chr(13)
            SQL = SQL + " L.Lote AS Lote," + Chr(13)
            SQL = SQL + " L.Valor AS Valor," + Chr(13)
            SQL = SQL + " L.Registro AS Registro," + Chr(13)
            SQL = SQL + " L.Historico AS Historico" + Chr(13)
            SQL = SQL + " FROM  ContLancamento L , ContPlano D , ContPlano C" + Chr(13)
            SQL = SQL + " WHERE L.Empresa = D.Empresa" + Chr(13)
            SQL = SQL + " AND   L.Empresa = C.Empresa" + Chr(13)
            SQL = SQL + " AND   L.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   L.Data BETWEEN " + MSqlDat("01/01/" + Format(TblWorkEmp("Data"), "YYYY")) + " AND " + MSqlDat(Format(TblWorkEmp("Data"), "DD/MM/YYYY")) + Chr(13)
            SQL = SQL + " AND   L.Debite = D.Redutor" + Chr(13)
            SQL = SQL + " AND   L.Credite = C.Redutor" + Chr(13)
            SQL = SQL + " ORDER BY L.Data,L.Registro "
            '********************************************************************************************
            Termometro.Min = 0
            Termometro.Value = 0
            Termometro.Max = PSqlCount(SQL)
            Termometro.Visible = True
            '********************************************************************************************
            Set TblConsLcto = AbreTabela.SqlSELECT(SQL)
            If Not ((TblConsLcto.EOF)) Then
                TblConsLcto.MoveFirst
                While Not (TblConsLcto.EOF)
                    SQL = " SELECT DECODE(Ccusto,'00000',' ') AS CCusto,Valor FROM ContLancamentoCCusto" + Chr(13)
                    SQL = SQL + " WHERE Registro = " + MSqlStr(TblConsLcto("Registro")) + Chr(13)
                    SQL = SQL + " AND   DC = " + MSqlStr("D")
                    SQL = SQL + " ORDER BY Ccusto"
                    Set TblConsLctoCC = AbreTabela.SqlSELECT(SQL)
                    If Not ((TblConsLctoCC.EOF)) Then
                       TblConsLctoCC.MoveFirst
                       While Not (TblConsLctoCC.EOF)
                            Print #1, Format(TblConsLcto("Data"), "DDMMYYYY");
                            Print #1, MLeftSt(TblConsLcto("Debite"), 28);
                            Print #1, MLeftSt(TblConsLctoCC("CCusto"), 28);
                            Print #1, MLeftSt(TblConsLcto("Credite"), 28);
                            Print #1, PFormat(TblConsLctoCC("Valor") * 100, "{#################}");
                            Print #1, "D";
                            Print #1, MLeftSt(TblConsLcto("Lote"), 12);
                            Print #1, MLeftSt(TblConsLcto("Registro"), 12);
                            Print #1, MLeftSt(TblConsLcto("Historico"), 150)
                           TblConsLctoCC.MoveNext
                       Wend
                    End If
                    Set TblConsLctoCC = Nothing
                    Print #1, Format(TblConsLcto("Data"), "DDMMYYYY");
                    Print #1, MLeftSt(TblConsLcto("Credite"), 28);
                    Print #1, Space(28);
                    Print #1, MLeftSt(TblConsLcto("Debite"), 28);
                    Print #1, PFormat(TblConsLcto("Valor") * 100, "{#################}");
                    Print #1, "C";
                    Print #1, MLeftSt(TblConsLcto("Lote"), 12);
                    Print #1, MLeftSt(TblConsLcto("Registro"), 12);
                    Print #1, MLeftSt(TblConsLcto("Historico"), 150)
                    '************************************************************************************
                    Termometro.Value = Termometro.Value + 1: DoEvents
                    '************************************************************************************
                    TblConsLcto.MoveNext
                Wend
                Set TblConsLcto = Nothing
            End If
            Close #1
        End If
        If ChkTipo(412).Value = 1 Then
            '****************************************************************************************
            ArqTxt = TxtArqTexto + "_412.TXT"
            Open ArqTxt For Output As #1
            '****************************************************************************************
            LblArquivo.Visible = True
            LblArquivo.Caption = " ANALISANDO " + ArqTxt: DoEvents
            '****************************************************************************************
            MesBase = Format(TblWorkEmp("Data"), "MM")
            AnoBase = Format(TblWorkEmp("Data"), "YY")
            '****************************************************************************************
            SQL = " SELECT" + Chr(13)
            SQL = SQL + " MesAno AS MesAno," + Chr(13)
            SQL = SQL + " Classificacao AS Classificacao," + Chr(13)
            SQL = SQL + " SaldoInicial AS Inicial," + Chr(13)
            SQL = SQL + " Debito AS Debito," + Chr(13)
            SQL = SQL + " Credito AS Credito," + Chr(13)
            SQL = SQL + " SaldoFinal AS Final" + Chr(13)
            SQL = SQL + " FROM  ContPlanoSaldo" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   ABS(SaldoInicial) + ABS(Debito) + ABS(Credito) + ABS(SaldoFinal) > 0" + Chr(13)
            SQL = SQL + " AND   SUBSTR(MesAno,1,2) <= " + MSqlStr(MesBase) + Chr(13)
            SQL = SQL + " AND   SUBSTR(MesAno,3,2) = " + MSqlStr(AnoBase) + Chr(13)
            SQL = SQL + " ORDER BY MesAno,Classificacao"
            '********************************************************************************************
            Termometro.Min = 0
            Termometro.Value = 0
            Termometro.Max = PSqlCount(SQL)
            Termometro.Visible = True
            '********************************************************************************************
            Set TblConsSdo = AbreTabela.SqlSELECT(SQL)
            If Not ((TblConsSdo.EOF)) Then
                TblConsSdo.MoveFirst
                While Not (TblConsSdo.EOF)
                    Print #1, Format(MDataUlt(TblConsSdo("MesAno")), "DDMMYYYY");
                    Print #1, MLeftSt(TblConsSdo("Classificacao"), 28);
                    Print #1, PFormat(Abs(TblConsSdo("Inicial")) * 100, "{#################}");
                    If TblConsSdo("Inicial") > 0 Then
                       Print #1, "C";
                    Else
                       Print #1, "D";
                    End If
                    Print #1, PFormat(Abs(TblConsSdo("Debito")) * 100, "{#################}");
                    Print #1, PFormat(Abs(TblConsSdo("Credito")) * 100, "{#################}");
                    Print #1, PFormat(Abs(TblConsSdo("Final")) * 100, "{#################}");
                    If TblConsSdo("Final") > 0 Then
                       Print #1, "C"
                    Else
                       Print #1, "D"
                    End If
                    '************************************************************************************
                    Termometro.Value = Termometro.Value + 1: DoEvents
                    '************************************************************************************
                    TblConsSdo.MoveNext
                Wend
                Set TblConsSdo = Nothing
            End If
            Close #1
        End If
        If ChkTipo(492).Value = 1 Then
            '****************************************************************************************
            ArqTxt = TxtArqTexto + "_492.TXT"
            Open ArqTxt For Output As #1
            '****************************************************************************************
            LblArquivo.Visible = True
            LblArquivo.Caption = " ANALISANDO " + ArqTxt: DoEvents
            '****************************************************************************************
            SQL = " SELECT" + Chr(13)
            SQL = SQL + " Classificacao AS Classificacao," + Chr(13)
            SQL = SQL + " Descricao AS Descricao," + Chr(13)
            SQL = SQL + " DECODE(Elementar,'E','A','S') AS Tipo" + Chr(13)
            SQL = SQL + " FROM  ContPlano" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   TRIM(Classificacao) >= " + MSqlStr("1") + Chr(13)
            SQL = SQL + " ORDER BY Classificacao"
            '********************************************************************************************
            Termometro.Min = 0
            Termometro.Value = 0
            Termometro.Max = PSqlCount(SQL)
            Termometro.Visible = True
            '********************************************************************************************
            Set TblConsPlano = AbreTabela.SqlSELECT(SQL)
            If Not ((TblConsPlano.EOF)) Then
                TblConsPlano.MoveFirst
                While Not (TblConsPlano.EOF)
                    Print #1, Format(TblWorkEmp("Data"), "DDMMYYYY");
                    Print #1, MLeftSt(TblConsPlano("Classificacao"), 28);
                    Print #1, MLeftSt(TblConsPlano("Tipo"), 1);
                    If Len(Trim(TblConsPlano("Classificacao"))) = 13 Then Print #1, MLeftSt(Left(TblConsPlano("Classificacao"), 6), 28);
                    If Len(Trim(TblConsPlano("Classificacao"))) = 6 Then Print #1, MLeftSt(Left(TblConsPlano("Classificacao"), 4), 28);
                    If Len(Trim(TblConsPlano("Classificacao"))) = 4 Then Print #1, MLeftSt(Left(TblConsPlano("Classificacao"), 2), 28);
                    If Len(Trim(TblConsPlano("Classificacao"))) = 2 Then Print #1, MLeftSt(Left(TblConsPlano("Classificacao"), 1), 28);
                    If Len(Trim(TblConsPlano("Classificacao"))) = 1 Then Print #1, MLeftSt(" ", 28);
                    Print #1, MLeftSt(TblConsPlano("Descricao"), 45)
                    '************************************************************************************
                    Termometro.Value = Termometro.Value + 1: DoEvents
                    '************************************************************************************
                    TblConsPlano.MoveNext
                Wend
                Set TblConsPlano = Nothing
            End If
            Close #1
        End If
        If ChkTipo(493).Value = 1 Then
            '****************************************************************************************
            ArqTxt = TxtArqTexto + "_493.TXT"
            Open ArqTxt For Output As #1
            '****************************************************************************************
            LblArquivo.Visible = True
            LblArquivo.Caption = " ANALISANDO " + ArqTxt: DoEvents
            '****************************************************************************************
            SQL = " SELECT Codigo,Nome FROM CadCCusto" + Chr(13)
            SQL = SQL + " WHERE Codigo IN (" + Chr(13)
            SQL = SQL + "                  SELECT" + Chr(13)
            SQL = SQL + "                  Codigo" + Chr(13)
            SQL = SQL + "                  FROM CaDCCusto" + Chr(13)
            SQL = SQL + "                  MINUS" + Chr(13)
            SQL = SQL + "                  SELECT CCusto FROM   ContLancamentoCCusto" + Chr(13)
            SQL = SQL + "                  WHERE DC = 'D'" + Chr(13)
            SQL = SQL + "                  AND   Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "                  AND Registro IN (SELECT Registro FROM ContLancamento" + Chr(13)
            SQL = SQL + "                                   WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + "                                   AND   Data BETWEEN " + MSqlDat("01/01/" + Format(TblWorkEmp("Data"), "YYYY")) + " AND " + MSqlDat(Format(TblWorkEmp("Data"), "DD/MM/YYYY")) + Chr(13)
            SQL = SQL + "                                  )" + Chr(13)
            SQL = SQL + "                  )" + Chr(13)
            SQL = SQL + " ORDER BY Codigo"
            '********************************************************************************************
            Termometro.Min = 0
            Termometro.Value = 0
            Termometro.Max = PSqlCount(SQL)
            Termometro.Visible = True
            '********************************************************************************************
            Set TblConsCC = AbreTabela.SqlSELECT(SQL)
            If Not ((TblConsCC.EOF)) Then
                TblConsCC.MoveFirst
                While Not (TblConsCC.EOF)
                    Print #1, Format(TblWorkEmp("Data"), "DDMMYYYY");
                    Print #1, MLeftSt(TblConsCC("Codigo"), 28);
                    Print #1, MLeftSt(TblConsCC("Nome"), 45)
                    '************************************************************************************
                    Termometro.Value = Termometro.Value + 1: DoEvents
                    '************************************************************************************
                    TblConsCC.MoveNext
                Wend
                Set TblConsCC = Nothing
            End If
            Close #1
        End If
    End If
    '****************************************************************************************************
    Termometro.Visible = False
    LblArquivo.Visible = False
    '****************************************************************************************************
    Screen.MousePointer = 0
    Unload Me
End Sub
Private Sub TxtArqTexto_GotFocus()
    TxtArqTexto.SelStart = 0
    TxtArqTexto.SelLength = Len(TxtArqTexto)
    TxtArqTexto.BackColor = &H80000016
End Sub
Private Sub TxtArqTexto_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
       KeyAscii = 0
     SendKeys "{TAB}"
     Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtArqTexto_LostFocus()
    TxtArqTexto.BackColor = &H80000005
End Sub
Private Sub CmdBusCam_Click()
    FocoPoint = True
    Set Foco = Me.TxtArqTexto
    FrmCaminho.Show
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
