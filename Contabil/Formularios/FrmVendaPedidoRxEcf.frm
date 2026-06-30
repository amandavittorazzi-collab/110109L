VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Begin VB.Form FrmVendaPedidoRxEcf 
   Caption         =   "Gerador de Pedidos Base ECF"
   ClientHeight    =   6375
   ClientLeft      =   60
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
   Icon            =   "FrmVendaPedidoRxEcf.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame FraPrincipal 
      Height          =   6315
      Left            =   0
      TabIndex        =   0
      Top             =   30
      Width           =   11445
      Begin VB.CommandButton CmdDestinatario 
         Caption         =   "&Destinatário"
         Height          =   885
         Left            =   9300
         Picture         =   "FrmVendaPedidoRxEcf.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   31
         Top             =   5310
         Width           =   1515
      End
      Begin VB.Frame FraDestitanario 
         Height          =   3045
         Left            =   360
         TabIndex        =   8
         Top             =   2200
         Width           =   10500
         Begin VB.TextBox TxtObservacao 
            Height          =   1200
            Left            =   1415
            MaxLength       =   255
            MultiLine       =   -1  'True
            ScrollBars      =   2  'Vertical
            TabIndex        =   28
            Top             =   1770
            Width           =   7335
         End
         Begin VB.TextBox TxtDestinatario 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1415
            MaxLength       =   7
            TabIndex        =   10
            Top             =   250
            Width           =   1000
         End
         Begin VB.TextBox TxtTransportador 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1415
            MaxLength       =   11
            TabIndex        =   13
            Top             =   600
            Width           =   1300
         End
         Begin VB.TextBox TxtTipoMovimento 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1415
            Locked          =   -1  'True
            MaxLength       =   3
            TabIndex        =   23
            Top             =   1300
            Width           =   580
         End
         Begin VB.TextBox TxtCfop 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   7950
            MaxLength       =   4
            TabIndex        =   26
            Top             =   1300
            Width           =   600
         End
         Begin VB.TextBox TxtPlaca 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   9360
            MaxLength       =   10
            TabIndex        =   16
            Top             =   600
            Width           =   1000
         End
         Begin VB.TextBox TxtAssociado 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1415
            MaxLength       =   4
            TabIndex        =   18
            Top             =   950
            Width           =   1000
         End
         Begin VB.TextBox TxtFrete 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   10050
            MaxLength       =   10
            TabIndex        =   21
            Top             =   950
            Width           =   320
         End
         Begin VB.Label LblObservacao 
            AutoSize        =   -1  'True
            Caption         =   "&Observações :"
            Height          =   210
            Left            =   150
            TabIndex        =   27
            Top             =   1770
            Width           =   1080
         End
         Begin VB.Label LblDest 
            AutoSize        =   -1  'True
            Caption         =   "&Destinatário :"
            Height          =   210
            Left            =   150
            TabIndex        =   9
            Top             =   250
            Width           =   945
         End
         Begin VB.Label LblDestinatarioDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   2450
            TabIndex        =   11
            Top             =   250
            Width           =   5895
         End
         Begin VB.Label LblTransp 
            AutoSize        =   -1  'True
            Caption         =   "&Transportador :"
            Height          =   210
            Left            =   150
            TabIndex        =   12
            Top             =   600
            Width           =   1125
         End
         Begin VB.Label LblTransportadorDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   2750
            TabIndex        =   14
            Top             =   600
            Width           =   5595
         End
         Begin VB.Label LblTipoMovimentoDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   2000
            TabIndex        =   24
            Top             =   1300
            Width           =   5205
         End
         Begin VB.Label LblTipoMovimento 
            AutoSize        =   -1  'True
            Caption         =   "&Tipo Movto :"
            Height          =   210
            Left            =   150
            TabIndex        =   22
            Top             =   1300
            Width           =   870
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "&CFPO :"
            Height          =   210
            Index           =   2
            Left            =   7245
            TabIndex        =   25
            Top             =   1300
            Width           =   495
         End
         Begin VB.Label LblPlaca 
            AutoSize        =   -1  'True
            Caption         =   "&Placa :"
            Height          =   210
            Left            =   8550
            TabIndex        =   15
            Top             =   600
            Width           =   480
         End
         Begin VB.Label LblAssociadoDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            Height          =   315
            Left            =   2450
            TabIndex        =   19
            Top             =   950
            Width           =   5895
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            Caption         =   "&Associado :"
            Height          =   210
            Left            =   150
            TabIndex        =   17
            Top             =   950
            Width           =   870
         End
         Begin VB.Label LblFrete 
            AutoSize        =   -1  'True
            Caption         =   "&Frete 1-Dest 2-Emi :"
            Height          =   210
            Left            =   8550
            TabIndex        =   20
            Top             =   950
            Width           =   1425
         End
      End
      Begin VB.Frame Frame2 
         Height          =   825
         Index           =   0
         Left            =   360
         TabIndex        =   29
         Top             =   5280
         Width           =   8800
         Begin VB.CommandButton CmdOK 
            Height          =   500
            Left            =   240
            Picture         =   "FrmVendaPedidoRxEcf.frx":0614
            Style           =   1  'Graphical
            TabIndex        =   32
            ToolTipText     =   "Gerar Pedido"
            Top             =   210
            Width           =   4000
         End
         Begin VB.CommandButton CmdImpCancel 
            Cancel          =   -1  'True
            Height          =   500
            Left            =   4500
            Picture         =   "FrmVendaPedidoRxEcf.frx":0EDE
            Style           =   1  'Graphical
            TabIndex        =   30
            ToolTipText     =   "Sair"
            Top             =   210
            Width           =   4000
         End
      End
      Begin Threed.SSFrame FraCod 
         Height          =   2000
         Left            =   360
         TabIndex        =   1
         Top             =   180
         Width           =   10500
         _Version        =   65536
         _ExtentX        =   18521
         _ExtentY        =   3528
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
         Begin VB.CommandButton CmdAdd 
            Height          =   1485
            Left            =   3600
            Picture         =   "FrmVendaPedidoRxEcf.frx":11E8
            Style           =   1  'Graphical
            TabIndex        =   34
            Top             =   270
            Width           =   1860
         End
         Begin VB.ListBox ListaCupom 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   11.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1635
            Left            =   6000
            TabIndex        =   33
            ToolTipText     =   "DuploClick para Excluir"
            Top             =   300
            Width           =   3500
         End
         Begin VB.TextBox TxtData 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   200
            MaxLength       =   10
            TabIndex        =   3
            Top             =   900
            Width           =   1000
         End
         Begin VB.TextBox TxtCupom 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   2000
            MaxLength       =   6
            TabIndex        =   7
            Top             =   900
            Width           =   1065
         End
         Begin VB.TextBox TxtEcf 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1350
            MaxLength       =   2
            TabIndex        =   5
            Top             =   900
            Width           =   465
         End
         Begin Threed.SSOption OptMarca 
            Height          =   195
            Index           =   1
            Left            =   210
            TabIndex        =   36
            Top             =   1410
            Width           =   810
            _Version        =   65536
            _ExtentX        =   1429
            _ExtentY        =   344
            _StockProps     =   78
            Caption         =   "Linner"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSOption OptMarca 
            Height          =   195
            Index           =   2
            Left            =   1200
            TabIndex        =   37
            Top             =   1410
            Width           =   1875
            _Version        =   65536
            _ExtentX        =   3307
            _ExtentY        =   344
            _StockProps     =   78
            Caption         =   "Simus - e_conect"
            ForeColor       =   8388736
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label Label4 
            BackColor       =   &H80000002&
            Caption         =   "        DATA                  ECF       CUPOM          "
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000009&
            Height          =   210
            Left            =   6000
            TabIndex        =   35
            Top             =   90
            Width           =   3550
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            BackColor       =   &H80000002&
            Caption         =   "DATA"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000009&
            Height          =   210
            Left            =   195
            TabIndex        =   2
            Top             =   675
            Width           =   1005
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            Caption         =   "CUPOM"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000009&
            Height          =   225
            Index           =   0
            Left            =   2010
            TabIndex        =   6
            Top             =   675
            Width           =   1035
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            Caption         =   " ECF"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000009&
            Height          =   210
            Left            =   1350
            TabIndex        =   4
            Top             =   675
            Width           =   465
         End
      End
   End
End
Attribute VB_Name = "FrmVendaPedidoRxEcf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Arq As String
Dim CestaBasica As Boolean
Dim Condicao As String
Dim Volume As Double
Dim SeqCup As String
Private Sub Form_Load()
    ServerOk = "OK"
    '****************************************************************************************************************************
    GeraNomeTabelaDestinatario
    '****************************************************************************************************************************
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    On Error Resume Next
    Kill "C:\Linner\O*.CUP"
    '****************************************************************************************************************************
End Sub
Private Sub OptMarca_Click(Index As Integer, Value As Integer)
    Close
End Sub
Private Sub TxtData_GotFocus()
    If (TxtData = "" Or Val(TxtData) = 0) Then
        TxtData = CStr(TblWorkEmp("Data"))
    End If
    TxtData.SelStart = 0
    TxtData.SelLength = Len(TxtData)
    TxtData.BackColor = &H80000016
End Sub
Private Sub TxtData_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtData_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtData = "" Then
           TxtData = ""
           TxtEcf = ""
           TxtDestinatario.SetFocus
        Else
            SendKeys "{TAB}"
        End If
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtData_LostFocus()
    TxtData.BackColor = &H80000005
    If Len(TxtData) <> 0 Then
        Set Foco = Me.TxtData
        MascTip = "##/##/####": MascCpo = TxtData: Mascara: TxtData = MascRet
    End If
End Sub
Private Sub TxtEcf_GotFocus()
    TxtEcf.SelStart = 0
    TxtEcf.SelLength = Len(TxtEcf)
    TxtEcf.BackColor = &H80000016
End Sub
Private Sub TxtEcf_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEcf_KeyPress(KeyAscii As Integer)
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtEcf = "" Then
           TxtData = ""
           TxtDestinatario.SetFocus
           TxtCupom = ""
        Else
           SendKeys "{TAB}"
        End If
        Exit Sub
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtEcf_LostFocus()
    TxtEcf.BackColor = &H80000005
    If Len(TxtEcf) <> 0 Then
        MascTip = "##": MascCpo = TxtEcf: Mascara: TxtEcf = MascRet
        If TxtEcf > "50" Then
            TxtEcf.SetFocus
        End If
        SQL = "SELECT * FROM VendaPedidoEcfNfItem "
        SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
        SQL = SQL + " AND  Checkout = " + MSqlStr(TxtEcf)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
           MsgBox UCase("Ecf Sem Registro de Produtos" + Chr(13) + Chr(13) + "  para Emissão de N.Fiscal..."), vbExclamation, "Atenção ! ! !"
           TxtEcf.SetFocus
           Set TblCons = Nothing
           Exit Sub
        End If
        Set TblCons = Nothing
    End If
End Sub
Private Sub TxtCupom_GotFocus()
    TxtCupom.SelStart = 0
    TxtCupom.SelLength = Len(TxtCupom)
    TxtCupom.BackColor = &H80000016
End Sub
Private Sub TxtCupom_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
End Sub
Private Sub TxtCupom_KeyPress(KeyAscii As Integer)
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        If TxtCupom = "" Then
           TxtData = ""
           TxtEcf = ""
           TxtDestinatario.SetFocus
        Else
            CmdAdd.SetFocus
        End If
        Exit Sub
    End If

    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCupom_LostFocus()
    TxtCupom.BackColor = &H80000005
    If Len(TxtCupom) <> 0 Then
        MascTip = "######": MascCpo = TxtCupom: Mascara: TxtCupom = MascRet
    End If
End Sub
Private Sub CmdAdd_Click()
    If TxtData = "" Then Exit Sub
    If TxtEcf = "" Then Exit Sub
    If TxtCupom = "" Then Exit Sub
    If OptMarca(1).Value = True Then Tecnix
    If OptMarca(2).Value = True Then EConect
End Sub
Private Sub EConect()
        '************************************************************************************************************************
        FraPrincipal.Enabled = False
        '************************************************************************************************************************
        For A = 0 To ListaCupom.ListCount - 1
            If Left(ListaCupom.List(A), 20) = TxtData + " " + TxtEcf + " " + TxtCupom Then
                '****************************************************************************************************************
                Me.Hide
                MsgBox "Cupom já selecionado ...", vbExclamation, "Atenção !!!"
                Me.Show: DoEvents
                '****************************************************************************************************************
                FraPrincipal.Enabled = True
                '****************************************************************************************************************
                TxtEcf.SetFocus
                '****************************************************************************************************************
                Exit Sub
            End If
        Next A
        '************************************************************************************************************************
        Titulo = Me.Caption
        '************************************************************************************************************************
        SQL = " SELECT COUNT(*) FROM TB_BDC_DETALHE_CUPOM" + Chr(13)
        SQL = SQL + " WHERE DATA_VENDA = " + MSqlDat(TxtData) + Chr(13)
        SQL = SQL + " AND   NUMERO_LOJA = " + MSqlNum(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   NUMERO_PDV = " + MSqlNum(TxtEcf) + Chr(13)
        SQL = SQL + " AND   NUMERO_CUPOM = " + MSqlNum(TxtCupom)
        AbreTabela.SqlSELECT (SQL)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons(0) = 0 Then
            Me.Hide
            MsgBox "Não existe o CUPOM " + TxtCupom + " neste CHECK-OUT", vbCritical, "Atenção !!!"
            Me.Show: DoEvents
            '****************************************************************************************************************
            FraPrincipal.Enabled = True
            '****************************************************************************************************************
            TxtEcf.SetFocus
            '****************************************************************************************************************
            Exit Sub
         End If
        '************************************************************************************************************************
        If ListaCupom.ListCount = 0 Then
            Me.Hide
            Msg = MsgBox("ESTE CUPOM REFERE-SE A VENDA DE CESTA BASICA ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção!")
            Me.Show: DoEvents
            If Msg = vbNo Then
               CestaBasica = False
            Else
               CestaBasica = True
            End If
        End If
        '************************************************************************************************************************
        Me.Caption = "Selecionando o Cupom..."
        '************************************************************************************************************************
        SeqCup = MFormat(MVal(SeqCup) + 1, "####")
        '************************************************************************************************************************
        ListaCupom.AddItem (TxtData + " " + TxtEcf + " " + TxtCupom + "                " + SeqCup)
        '************************************************************************************************************************
        Arq = "C:\LINNER\O" + SeqCup + ".CUP"
        Open Arq For Output As #1
        '************************************************************************************************************************
        SQL = " SELECT * FROM TB_BDC_DETALHE_CUPOM" + Chr(13)
        SQL = SQL + " WHERE DATA_VENDA = " + MSqlDat(TxtData) + Chr(13)
        SQL = SQL + " AND   NUMERO_LOJA = " + MSqlNum(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   NUMERO_PDV = " + MSqlNum(TxtEcf) + Chr(13)
        SQL = SQL + " AND   NUMERO_CUPOM = " + MSqlNum(TxtCupom)
        AbreTabela.SqlSELECT (SQL)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If TblCons("Situacao_Detalhe") = 1 Then
                    Print #1, "2 ";
                Else
                    Print #1, "5 ";
                End If
                Print #1, PFormat(TblCons("Codigo_Ean"), "{#############}");
                Print #1, " ";
                Print #1, PFormat(TblCons("Codigo_Produto"), "{######}");
                If MDec(TblCons("Quantidade")) = 0 Then
                   Print #1, PFormat(TblCons("Quantidade"), "{99999#}");
                Else
                   Print #1, PFormat(TblCons("Quantidade"), "{9#.###}");
                End If
                Print #1, " ";
                Print #1, Left(TblCons("Descricao") + Space(13), 13);
                Print #1, " ";
                Print #1, "00";
                Print #1, "00";
                Print #1, PFormat(TblCons("Total") - TblCons("Ajuste_Negativo") + TblCons("Ajuste_Positivo"), "{99999#.##}");
                Print #1, "0001000000.000         00"
                TblCons.MoveNext
            Wend
        End If
        Close
        '************************************************************************************************************************
        Me.Caption = Titulo
        '************************************************************************************************************************
        TxtData = ""
        TxtEcf = ""
        TxtCupom = ""
        '************************************************************************************************************************
        FraPrincipal.Enabled = True
        '************************************************************************************************************************
        TxtData.SetFocus
        '************************************************************************************************************************
End Sub
Private Sub Tecnix()
        '************************************************************************************************************************
        FraPrincipal.Enabled = False
        '************************************************************************************************************************
        For A = 0 To ListaCupom.ListCount - 1
            If Left(ListaCupom.List(A), 20) = TxtData + " " + TxtEcf + " " + TxtCupom Then
                '****************************************************************************************************************
                Me.Hide
                MsgBox "Cupom já selecionado ...", vbExclamation, "Atenção !!!"
                Me.Show: DoEvents
                '****************************************************************************************************************
                FraPrincipal.Enabled = True
                '****************************************************************************************************************
                TxtEcf.SetFocus
                '****************************************************************************************************************
                Exit Sub
            End If
        Next A
        '************************************************************************************************************************
        Titulo = Me.Caption
        '************************************************************************************************************************
        If ArquivExiste("C:\LINNER\OUTNFF.TXT") Then Kill "C:\LINNER\OUTNFF.TXT"
        '************************************************************************************************************************
        If CDate(TxtData) = CDate(TblWorkEmp("Data")) Then
            '********************************************************************************************************************
            Arq = "F:\Varejo\Out" + TxtEcf + ".TXT"
            If Not (ArquivExiste(Arq)) Then
                Me.Hide
                MsgBox "Não existe este o arquivo " + Arq, vbCritical, "Atenção !!!"
                Me.Show: DoEvents
                '****************************************************************************************************************
                FraPrincipal.Enabled = True
                '****************************************************************************************************************
                TxtEcf.SetFocus
                '****************************************************************************************************************
                Exit Sub
            End If
            '********************************************************************************************************************
            Arq = "C:\Linner\NotaEcf.Bat"
            Open Arq For Output As #1
            Print #1, "@Echo Off"
            Print #1, "Cls"
            Print #1, "COPY F:\Varejo\Out" + TxtEcf + ".TXT C:\LINNER\OUTNFF.TXT"
            Close #1
            '********************************************************************************************************************
            Me.Caption = "Copiando Arquivos ..."
            '********************************************************************************************************************
            RetVal = Shell(Arq, vbMinimizedFocus)
            '********************************************************************************************************************
            WhileArquivExiste ("C:\LINNER\OUTNFF.TXT")
            '************************************************************************************************************************
        Else
            If Not (ArquivExiste("F:\VENDAS\O" + Left(TxtData, 2) + Mid(TxtData, 4, 2) + TblWorkEmp("Empresa") + "C.ARJ")) Then
                Me.Hide
                MsgBox "Não existe este o arquivo F:\VENDAS\O" + Left(TxtData, 2) + Mid(TxtData, 4, 2) + TblWorkEmp("Empresa") + "C.ARJ", vbCritical, "Atenção !!!"
                Me.Show: DoEvents
                '****************************************************************************************************************
                FraPrincipal.Enabled = True
                '****************************************************************************************************************
                TxtData.SetFocus
                '****************************************************************************************************************
                Exit Sub
            End If
            '************************************************************************************************************************
            If ArquivExiste("C:\LINNER\OUTNFF.OKK") Then Kill "C:\LINNER\OUTNFF.OKK"
            '************************************************************************************************************************
            Arq = "C:\LINNER\NOTAECF.BAT"
            Open Arq For Output As #1
            Print #1, "@ECHO OFF"
            Print #1, "CLS"
            Print #1, "DEL C:\LINNER\OUT*.*"
            Print #1, "F:"
            Print #1, "CD \VAREJO\TEMP"
            Print #1, "F:\UTIL\ARJ E F:\VENDAS\O" + Left(TxtData, 2) + Mid(TxtData, 4, 2) + TblWorkEmp("Empresa") + "C /Y"
            Print #1, "CD \VAREJO"
            Print #1, "COPY F:\VAREJO\TEMP\OUT" + TxtEcf + ".TXT C:\LINNER\OUTNFF.TXT"
            Print #1, "COPY C:\LINNER\NOTAECF.BAT C:\LINNER\OUTNFF.OKK"
            Close #1
            '********************************************************************************************************************
            Me.Caption = "Descompactando Arquivos ..."
            '********************************************************************************************************************
           '********************************************************************************************************************
            RetVal = Shell(Arq, vbMinimizedFocus)
            '********************************************************************************************************************
            WhileArquivExiste ("C:\LINNER\OUTNFF.OKK")
            '************************************************************************************************************************
             '********************************************************************************************************************
            Arq = "C:\LINNER\OUTNFF.TXT"
            If Not (ArquivExiste(Arq)) Then
                Me.Hide
                MsgBox "Não existe este o arquivo F:\Varejo\TEMP\Out" + TxtEcf + ".TXT", vbCritical, "Atenção !!!"
                Me.Show: DoEvents
                '****************************************************************************************************************
                FraPrincipal.Enabled = True
                '****************************************************************************************************************
                TxtData.SetFocus
                '****************************************************************************************************************
                Exit Sub
            End If
            '********************************************************************************************************************
        End If
        '************************************************************************************************************************
        Me.Caption = "Localizando o Cupom..."
        '************************************************************************************************************************
        Arq = "C:\LINNER\OUTNFF.TXT"
        Open Arq For Input As #1
        While Not (EOF(1))
            Line Input #1, Wz
            If Left(Wz, 16) = "1 CUPOM : " + TxtCupom Then GoTo 1000
        Wend
        Close #1
        '************************************************************************************************************************
        Me.Caption = Titulo
        '************************************************************************************************************************
        Me.Hide
        MsgBox "Não existe o CUPOM " + TxtCupom + " neste CHECK-OUT", vbCritical, "Atenção !!!"
        Me.Show: DoEvents
        '************************************************************************************************************************
        FraPrincipal.Enabled = True
        '************************************************************************************************************************
        TxtCupom.SetFocus
        '************************************************************************************************************************
        Exit Sub
1000
        '************************************************************************************************************************
        If ListaCupom.ListCount = 0 Then
            Me.Hide
            Msg = MsgBox("ESTE CUPOM REFERE-SE A VENDA DE CESTA BASICA ???", vbQuestion + vbYesNo + vbDefaultButton2, "Atenção!")
            Me.Show: DoEvents
            If Msg = vbNo Then
               CestaBasica = False
            Else
               CestaBasica = True
            End If
        End If
        '************************************************************************************************************************
        Me.Caption = "Selecionando o Cupom..."
        '************************************************************************************************************************
        SeqCup = MFormat(MVal(SeqCup) + 1, "####")
        '************************************************************************************************************************
        ListaCupom.AddItem (TxtData + " " + TxtEcf + " " + TxtCupom + "                " + SeqCup)
        '************************************************************************************************************************
        Arq = "C:\Linner\O" + SeqCup + ".CUP"
        '************************************************************************************************************************
        Open Arq For Output As #2
        While Not (EOF(1))
            Line Input #1, Wz
            If Left(Wz, 1) = "3" Then GoTo 2000
            If Left(Wz, 1) = "2" Or Left(Wz, 1) = "5" Then
                If Mid(Wz, 3, 1) = "0" And Mid(Wz, 10, 1) = "2" And Mid(Wz, 15, 1) = "0" Then
                    CodRedutor = Mid(Wz, 17, 5) + "-" + Mid(Wz, 22, 1)
                    Calcular = 0: WZA = Left(CodRedutor, 5)
                    For AA = 1 To Len(WZA)
                        Calcular = Calcular + Val(Mid(WZA, AA, 1)) * (Len(WZA) + 2 - AA)
                    Next AA
                    DACR = Calcular - Int(Calcular / 11) * 11: DACV = 11 - DACR
                    If DACV = 10 Or DACV = 11 Then Calcular = 0 Else Calcular = DACV
                    CodRedutor = Left(CodRedutor, 5) + "-" + Right(Str(Calcular), 1)
                Else
                    CodRedutor = Mid(Wz, 17, 5) + "-" + Mid(Wz, 22, 1)
                End If
                Print #2, Left(Wz, 16) + Left(CodRedutor, 5) + Right(CodRedutor, 1) + Mid(Wz, 23)
            End If
        Wend
2000
        Close
        '************************************************************************************************************************
        Me.Caption = Titulo
        '************************************************************************************************************************
        TxtData = ""
        TxtEcf = ""
        TxtCupom = ""
        '************************************************************************************************************************
        FraPrincipal.Enabled = True
        '************************************************************************************************************************
        TxtData.SetFocus
        '************************************************************************************************************************
End Sub
Private Sub ListaCupom_DblClick()
        LstSeq = Right(ListaCupom.List(ListaCupom.ListIndex), 4)
        '************************************************************************************************************************
        ListaCupom.RemoveItem (ListaCupom.ListIndex)
        '************************************************************************************************************************
        ArqSeq = "C:\Linner\O" + LstSeq + ".CUP"
        '************************************************************************************************************************
        If ArquivExiste(Arq) Then
           Kill Arq
        End If
End Sub
Private Sub TxtDestinatario_GotFocus()
    '******************************************************************
    TxtEcf = ""
    TxtData = ""
    TxtCupom = ""
    '******************************************************************
    MensStatusBar "[F1]-Grid"
    TxtDestinatario.SelStart = 0
    TxtDestinatario.SelLength = Len(TxtDestinatario)
    TxtDestinatario.BackColor = &H80000016
End Sub
Private Sub TxtDestinatario_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtDestinatario = ""
        FocoPoint = True
        Set Foco = Me.TxtDestinatario
        If UCase(TabelaDestinatario) = UCase("CADCLIENTE") Then
            FrmGridCadCliente.Show
        Else
            FrmGridCadDestinatario.Show
        End If
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDestinatario_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDestinatario_LostFocus()
    TxtDestinatario.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtDestinatario) <> 0 Then
        MascTip = "#####-#": MascCpo = TxtDestinatario: Mascara: TxtDestinatario = MascRet
        DescricaoDestinatario
    End If
End Sub
Private Sub DescricaoDestinatario()
    On Error Resume Next
    SQL = "SELECT * FROM " + TabelaDestinatario + "   WHERE Codigo = " + AspTip + TxtDestinatario + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        SQL = "SELECT * FROM Cep WHERE Codigo = " + MSqlStr(TblCons("Cep"))
        Set TblConsCep = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsCep.EOF) Then
            LblDestinatarioDescricao.Caption = TblCons("Nome") + "-" + TblConsCep("UF")
            Condicao = TblCons("Condicao1")
        End If
        Set TblConsCep = Nothing
    Else
        LblDestinatarioDescricao.Caption = ""
        If TxtDestinatario <> "" Then
            MsgBox "Destinatario Não Cadastrado", vbExclamation, "Atenção ! ! !"
            TxtDestinatario.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTransportador_GotFocus()
    MensStatusBar "[F1]-Transp   [F9]-Fornec"
    TxtTransportador.SelStart = 0
    TxtTransportador.SelLength = Len(TxtTransportador)
    TxtTransportador.BackColor = &H80000016
End Sub
Private Sub TxtTransportador_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTransportador = ""
        FocoPoint = True
        Set Foco = Me.TxtTransportador
        If KeyCode = vbKeyF1 Then FrmGridVendaTransportador.Show
        If KeyCode = vbKeyF9 Then FrmGridCadFornecedor.Show
        If Len(Trim(TxtTransportador)) = 7 Then
            TxtTransportador = TxtTransportador + "/000"
        End If
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTransportador_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTransportador_LostFocus()
    TxtTransportador.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTransportador) <> 0 Then
        If Len(Trim(TxtTransportador)) <= 7 Then
            TxtTransportador = TxtTransportador + "/000"
        End If
        MascTip = "#####-#/###": MascCpo = TxtTransportador: Mascara: TxtTransportador = MascRet
        DescricaoTransportador
    End If
End Sub
Private Sub DescricaoTransportador()
    On Error Resume Next
    If Len(Trim(TxtTransportador)) = 7 Then
        TxtTransportador = TxtTransportador + "/000"
    End If
    SQL = "SELECT * FROM CadFornecedor WHERE Codigo = " + AspTip + Left(TxtTransportador, 7) + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblTransportadorDescricao.Caption = TblCons("Nome")
    Else
        LblTransportadorDescricao.Caption = ""
        If TxtTransportador <> "" Then
            MsgBox "Fornecedor/Transportador Não Cadastrado", vbExclamation, "Atenção ! ! !"
            TxtTransportador.SetFocus
        End If
    End If
    Set TblCons = Nothing
    If Right(TxtTransportador, 3) <> "000" Then
        SQL = "SELECT * FROM VendaTransportador WHERE Codigo = " + AspTip + Left(TxtTransportador, 7) + AspTip + " AND Transportador = " + AspTip + Right(TxtTransportador, 3) + AspTip
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            LblTransportadorDescricao.Caption = LblTransportadorDescricao.Caption + " " + TblCons("Motorista")
            TxtPlaca = TblCons("Placa")
        Else
            LblTransportadorDescricao.Caption = ""
            If TxtTransportador <> "" Then
                MsgBox "Transportador do Fornecedor Não Cadastrado", vbExclamation, "Atenção ! ! !"
                TxtTransportador.SetFocus
            End If
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtPlaca_GotFocus()
    If TxtPlaca = "AAA-0000" Or TxtPlaca = "AAA 0000" Then TxtPlaca = ""
    TxtPlaca.SelStart = 0
    TxtPlaca.SelLength = Len(TxtPlaca)
    TxtPlaca.BackColor = &H80000016
End Sub
Private Sub TxtPlaca_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPlaca_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtPlaca_LostFocus()
    TxtPlaca.BackColor = &H80000005
    If TxtPlaca <> "" Then
        If Not (Mid(TxtPlaca, 4, 1) = " " Or Mid(TxtPlaca, 4, 1) = "-") Then
            MsgBox "Use o seguinte formato para a Placa ABC 1234", vbExclamation, "Atenção ! ! !"
            TxtPlaca.SetFocus
            Exit Sub
        End If
        For A = 1 To 3
            If Mid(TxtPlaca, A, 1) < "A" Or Mid(TxtPlaca, A, 1) > "Z" Then
                MsgBox "Use o seguinte formato para a Placa ABC 1234", vbExclamation, "Atenção ! ! !"
                TxtPlaca.SetFocus
                Exit Sub
            End If
        Next A
        For A = 5 To 8
            If Mid(TxtPlaca, A, 1) < "0" Or Mid(TxtPlaca, A, 1) > "9" Then
                MsgBox "Use o seguinte formato para a Placa ABC 1234", vbExclamation, "Atenção ! ! !"
                TxtPlaca.SetFocus
                Exit Sub
            End If
        Next A
    End If
End Sub
Private Sub TxtFrete_GotFocus()
    If TxtFrete = "" Then TxtFrete = "2"
    TxtFrete.SelStart = 0
    TxtFrete.SelLength = Len(TxtFrete)
    TxtFrete.BackColor = &H80000016
End Sub
Private Sub TxtFrete_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFrete_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtFrete_LostFocus()
    TxtFrete.BackColor = &H80000005
End Sub
Private Sub TxtAssociado_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtAssociado.SelStart = 0
    TxtAssociado.SelLength = Len(TxtAssociado)
    TxtAssociado.BackColor = &H80000016
End Sub
Private Sub TxtAssociado_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtAssociado = ""
        FocoPoint = True
        Set Foco = Me.TxtAssociado
        Transfer = "": FrmGridCadAssociado.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtAssociado_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtAssociado_LostFocus()
    TxtAssociado.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtAssociado) <> 0 Then
        MascTip = "####": MascCpo = TxtAssociado: Mascara: TxtAssociado = MascRet
        DescricaoAssociado
    End If
End Sub
Private Sub DescricaoAssociado()
    On Error Resume Next
    SQL = "SELECT * FROM CadAssociado WHERE Codigo = " + AspTip + TxtAssociado + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblAssociadoDescricao.Caption = TblCons("Nome")
    Else
        LblAssociadoDescricao.Caption = ""
        If TxtAssociado <> "" Then
            MsgBox "Associado Não Cadastrado", vbExclamation, "Atenção ! ! !"
            TxtAssociado.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtTipomovimento_GotFocus()
    If TxtTipoMovimento = "" Then
        If TipoOracle = "VAREJO" Or TipoOracle = "TRANSFORMACAO" Then TxtTipoMovimento = "001"
    End If
    MensStatusBar "[F1]-Grid"
    TxtTipoMovimento.SelStart = 0
    TxtTipoMovimento.SelLength = Len(TxtTipoMovimento)
    TxtTipoMovimento.BackColor = &H80000016
End Sub
Private Sub TxtTipomovimento_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtTipoMovimento = ""
        FocoPoint = True
        Set Foco = Me.TxtTipoMovimento
        FrmGridCadTipoMovimento.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtTipomovimento_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtTipomovimento_LostFocus()
    TxtTipoMovimento.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtTipoMovimento) <> 0 Then
        MascTip = "###": MascCpo = TxtTipoMovimento: Mascara: TxtTipoMovimento = MascRet
        DescricaoTipomovimento
    End If
End Sub
Private Sub DescricaoTipomovimento()
    '****************************************************************************************************************************
    SQL = "SELECT Cep FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    CepEmp = TblCons("Cep")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Uf FROM Cep WHERE Codigo = " + AspTip + CepEmp + AspTip
    Set TblConsCep = AbreTabela.SqlSELECT(SQL)
    EmpUF = TblConsCep("Uf")
    Set TblConsCep = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadTipoMovimento WHERE Codigo = " + AspTip + TxtTipoMovimento + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        If Right(LblDestinatarioDescricao, 2) = EmpUF Then
            TxtCfop = "5" + Mid(TblCons("Cfop"), 2)
        Else
            TxtCfop = "6" + Mid(TblCons("Cfop"), 2)
            If Right(Trim(LblDocumentoEmitenteDescricao), 1) = "-" Then TxtCfop = "6" + Mid(TblCons("Cfop"), 2)
        End If
        LblTipomovimentoDescricao.Caption = TblCons("Nome")
    Else
        LblTipomovimentoDescricao.Caption = ""
        If TxtTipoMovimento <> "" Then
            MsgBox "TipoMovimento Não Cadastrado", vbExclamation, "Atenção ! ! !"
            TxtTipoMovimento.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtCfop_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtCfop.SelStart = 0
    TxtCfop.SelLength = Len(TxtCfop)
    TxtCfop.BackColor = &H80000016
End Sub
Private Sub TxtCfop_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtCfop = ""
        FocoPoint = True
        Set Foco = Me.TxtCfop
        FrmGridLivCFOP.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtCfop_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtCfop_LostFocus()
    TxtCfop.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtCfop) <> 0 Then
        MascTip = "####": MascCpo = TxtCfop: Mascara: TxtCfop = MascRet
        DescricaoCfop
    End If
End Sub
Private Sub DescricaoCfop()
    On Error Resume Next
    SQL = "SELECT * FROM LivCfop WHERE Codigo = " + AspTip + TxtCfop + AspTip
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblCfopDescricao.Caption = TblCons("Nome")
    Else
        LblCfopDescricao.Caption = ""
        If TxtCfop <> "" Then
            MsgBox "Cfop Não Cadastrado", vbExclamation, "Atenção ! ! !"
            TxtCfop.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtUsuarioCadastro_GotFocus()
    If TxtRegistro <> "" And TxtUsuarioCadastro = "" Then TxtUsuarioCadastro = UsuarioOracle
    TxtUsuarioCadastro.SelStart = 0
    TxtUsuarioCadastro.SelLength = Len(TxtUsuarioCadastro)
    TxtUsuarioCadastro.BackColor = &H80000016
End Sub
Private Sub TxtUsuarioCadastro_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtUsuarioCadastro_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: TabNavegacao.Tab = TabNavegacao.Tab + 1: SendKeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtObservacao_GotFocus()
    If TxtObservacao = "" Then
        TxtObservacao = "IMPOSTO REC.ATRAVES-CUPOM(S):" + PLstSel("T", ListaCupom, 20, "L", False)
        If CestaBasica = False Then
           TxtObservacao = TxtObservacao + "     NF EMITIDA DE ACORDO C/PARAGRAF.2o.ART.135-RICMS"
        Else
           TxtObservacao = TxtObservacao + "NF EMITIDA DE ACORDO C/PARAGRAF.2o.ART.135-RICMS [VENDA CESTA BASICA]"
        End If
    End If
    MensStatusBar "[F1]-Grid"
    TxtObservacao.SelStart = 0
    TxtObservacao.SelLength = Len(TxtObservacao)
    TxtObservacao.BackColor = &H80000016
End Sub
Private Sub TxtObservacao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtObservacao = ""
        FocoPoint = True
        Set Foco = Me.TxtObservacao
        FrmGridVendaObservacao.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtObservacao_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        On Error GoTo 100
        CmdOK.SetFocus
        Exit Sub
    End If
    If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    Exit Sub
100
    SendKeys "{TAB}"
End Sub
Private Sub TxtObservacao_LostFocus()
    MensStatusBar ""
    TxtObservacao.BackColor = &H80000005
End Sub
Private Sub CmdDestinatario_Click()
    FrmCadDestinatario.Show
End Sub
Private Sub CmdOk_Click()
    If ListaCupom.ListCount = 0 Then
        MsgBox "Selecione um Registro", vbExclamation, "Atenção !!!"
        TxtData.SetFocus
        Exit Sub
    End If
    '************************************************************************************************************************
    If TxtDestinatario = "" Then TxtDestinatario.SetFocus: Exit Sub
    If TxtTransportador = "" Then TxtTransportador.SetFocus: Exit Sub
    If TxtAssociado = "" Then TxtAssociado.SetFocus: Exit Sub
    If TxtFrete = "" Then TxtFrete.SetFocus: Exit Sub
    If TxtTipoMovimento = "" Then TxtTipoMovimento.SetFocus: Exit Sub
    If TxtCfop = "" Then TxtCfop.SetFocus: Exit Sub
    If TxtObservacao = "" Then TxtObservacao.SetFocus: Exit Sub
    '************************************************************************************************************************
    Close
    '************************************************************************************************************************
    Titulo = Me.Caption
    '************************************************************************************************************************
    Me.Caption = "Classificando os Produtos..."
    '************************************************************************************************************************
    If ArquivExiste("C:\LINNER\SOR") Then Kill "C:\LINNER\SOR"
    '************************************************************************************************************************
    If ArquivExiste("C:\LINNER\OUTNFF.SOR") Then Kill "C:\LINNER\OUTNFF.SOR"
    '************************************************************************************************************************
    Open "C:\LINNER\SOR" For Output As #1
    Print #1, "I 500 CR-DELIM;"
    For A = 0 To ListaCupom.ListCount - 1
        LstSeq = Right(ListaCupom.List(A), 4)
        '********************************************************************************************************************
        ArqSeq = "C:\Linner\O" + LstSeq + ".CUP"
        '********************************************************************************************************************
        If A = 0 Then
           Print #1, "S " + ArqSeq + ";"
        Else
           Print #1, "S+ " + ArqSeq + ";"
        End If
    Next A
    Print #1, "O C:\LINNER\OUTNFF.SOR;"
    Print #1, "K 17,22;"
    Print #1, "P0;"
    Print #1, "GO"
    Close #1
    '************************************************************************************************************************
    WhileArquivExiste ("C:\LINNER\SOR")
    '************************************************************************************************************************
    Arq = "F:\UTIL\SORTCOM.COM CF C:\LINNER\SOR"
    RetVal = Shell(Arq, vbMinimizedFocus)
    '************************************************************************************************************************
    Me.Caption = "Gerando o Pedido..."
    '************************************************************************************************************************
    WhileArquivExiste ("C:\LINNER\OUTNFF.SOR")
    '************************************************************************************************************************
    ImportarPedidos
    '************************************************************************************************************************
End Sub
Private Sub ImportarPedidos()
    MsLista = ""
    Dim AplicacaoCC(999) As String
    Dim AplicacaoVr(999) As Double
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoOk As Boolean
    Dim CpoTxt(99) As String
    Dim GerouRegistro As Boolean
    Dim Mult As Boolean
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    Quantidade = 0: Ac = 0
    Custo = 0
    CustoTotal = 0
    ValorTotal = 0
    ValorCupom = 0
    ValorDesconto = 0
    Diferenca = 0
    GerouRegistro = False
    '****************************************************************************************************************************
    Arq = "C:\LINNER\OUTNFF.SOR"
    Open Arq For Input As #1
    While Not (EOF(1))
        Line Input #1, Wz
        '****************************************************************************************************************
        If Left(Wz, 1) = "2" And Mid(Wz, 30, 8) = "DESCONTO" Then
            ValorDesconto = ValorDesconto + Abs(Val(Mid(Wz, 48, 9)))
            GoTo 1000
        End If
        '****************************************************************************************************************
        If InStr(Wz, "2 0000000000000 000000000001 DIFERENCA") <> 0 Then
           Diferenca = Diferenca + Val(Mid(Wz, 48, 9))
           GoTo 1000
        End If
        '****************************************************************************************************************
        If Ac = 0 Then
            GoSub GeraHead
            '****************************************************************************************************************
            AcProduto = Mid(Wz, 17, 5) + "-" + Mid(Wz, 22, 1)
            Quantidade = 0
            Custo = 0
            CustoTotal = 0
            '****************************************************************************************************************
            Ac = 1
        End If
        '****************************************************************************************************************
        If AcProduto <> Mid(Wz, 17, 5) + "-" + Mid(Wz, 22, 1) Then
            GoSub GeraProduto
            '****************************************************************************************************************
            AcProduto = Mid(Wz, 17, 5) + "-" + Mid(Wz, 22, 1)
            Quantidade = 0
            Custo = 0
            CustoTotal = 0
            '****************************************************************************************************************
        End If
        '********************************************************************************************************************
        If Left(Wz, 1) = "2" Then Multiplique = 1 Else Multiplique = -1
        Quantidade = Quantidade + Val(Mid(Wz, 23, 6)) * Multiplique
        CustoTotal = CustoTotal + Val(Mid(Wz, 48, 9)) * 100 * Multiplique + Diferenca * 100
        ValorTotal = ValorTotal + Val(Mid(Wz, 48, 9)) * 100 * Multiplique + Diferenca * 100
        ValorCupom = ValorCupom + Val(Mid(Wz, 48, 9)) * Multiplique + Diferenca * 100
        Diferenca = 0
        '********************************************************************************************************************
        
1000
    Wend
    '****************************************************************************************************************************
    If Diferenca <> 0 Then
        CustoTotal = CustoTotal + Diferenca * 100
        ValorTotal = ValorTotal + Diferenca * 100
        ValorCupom = ValorCupom + Diferenca * 100
        Diferenca = 0
    End If
    '****************************************************************************************************************************
    GoSub GeraProduto
    GoSub GeraParcela
    AcProduto = ""
    Quantidade = 0
    CustoTotal = 0
    SQL = "UPDATE VendaPedido SET"
    SQL = SQL + " ContabilCalcular = NULL,"
    SQL = SQL + " ValorContabil = " + MSqlNum(ValorCupom) + ","
    SQL = SQL + " ValorTotal = " + MSqlNum(ValorCupom) + ","
    SQL = SQL + " Desconto = 0"
    SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Close: Kill "C:\Linner\OutNff.*"
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    '****************************************************************************************************************************
    If GerouRegistro = False Then MsLista = "NENHUM REGISTRO..."
    Me.Hide
    MsgBox MsLista, , "GERADO PEDIDOS ..."
    FrmVendaPedido.Show
    Unload Me
    Exit Sub
GeraHead:
    '****************************************************************************************************************************
    '********************************************* HEAD PEDIDO ******************************************************************
    '****************************************************************************************************************************
    Data = TblWorkEmp("Data")
    DataMovimento = TxtData
    EntSai = "S"
    Empresa = TblWorkEmp("Empresa")
    Condicao = Condicao
    Comissao = "00"
    Prazo = "0"
    EmitidoOk = ""
    Serie = ""
    Nota = ""
    Destinatario = TxtDestinatario
    Transportador = TxtTransportador
    Placa = TxtPlaca
    Frete = TxtFrete
    Associado = TxtAssociado
    Ipi = 0
    Icms = 0
    OutrosDescontos = ValorDesconto
    SegFrete = 0
    Desconto = 0
    BaseIpi = 0
    BaseIcms = 0
    BaseIcmsSt = 0
    ValorContabil = 0
    ValorTotal = 0
    PesoLiquido = 0
    PesoBruto = 0
    Volume = 0
    TipoMovimento = TxtTipoMovimento
    Cfop = TxtCfop
    UsuarioCadastro = UsuarioOracle
    FreteItem = ""
    DescontoItem = ""
    Observacao = TxtObservacao
    '****************************************************************************************************************************
    SQL = "SELECT Max(Registro) AS Registro FROM VendaPedido"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(Empresa)
    Set TblVendaPedido = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblVendaPedido("Registro")) Then
        Registro = Empresa + "000001"
    Else
        Registro = CStr(Val(TblVendaPedido("Registro")) + 1)
    End If
    MascTip = "########": MascCpo = Registro: Mascara: Registro = MascRet
    NCpo = 0
    NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "########"
    MsLista = MsLista + "         " + Registro + Chr(13)
    '****************************************************************************************************************************
    '********************************************* CADASTRO 1 *******************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "DataPedido": CpoTxt(NCpo) = Data: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "DataMovimento": CpoTxt(NCpo) = DataMovimento: CpoMas(NCpo) = "##/##/####"
    NCpo = NCpo + 1: Cpo(NCpo) = "EntSai": CpoTxt(NCpo) = EntSai: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Condicao": CpoTxt(NCpo) = Condicao: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Comissao": CpoTxt(NCpo) = Comissao: CpoMas(NCpo) = "99#.###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = Empresa: CpoMas(NCpo) = "##"
    NCpo = NCpo + 1: Cpo(NCpo) = "EmitidoOk": CpoTxt(NCpo) = EmitidoOk: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "Serie": CpoTxt(NCpo) = Serie: CpoMas(NCpo) = "A3"
    NCpo = NCpo + 1: Cpo(NCpo) = "Nota": CpoTxt(NCpo) = Nota: CpoMas(NCpo) = "######"
    NCpo = NCpo + 1: Cpo(NCpo) = "Destinatario": CpoTxt(NCpo) = Destinatario: CpoMas(NCpo) = "#####-#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Transportador": CpoTxt(NCpo) = Transportador: CpoMas(NCpo) = "#####-#/###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Placa": CpoTxt(NCpo) = Placa: CpoMas(NCpo) = "A10"
    NCpo = NCpo + 1: Cpo(NCpo) = "Frete": CpoTxt(NCpo) = Frete: CpoMas(NCpo) = "#"
    NCpo = NCpo + 1: Cpo(NCpo) = "Associado": CpoTxt(NCpo) = Associado: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: Cpo(NCpo) = "Prazo": CpoTxt(NCpo) = Prazo: CpoMas(NCpo) = "A20"
    NCpo = NCpo + 1: Cpo(NCpo) = "Ipi": CpoTxt(NCpo) = Ipi: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Icms": CpoTxt(NCpo) = Icms: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "OutrosDescontos": CpoTxt(NCpo) = OutrosDescontos: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "SegFrete": CpoTxt(NCpo) = SegFrete: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "Desconto": CpoTxt(NCpo) = Desconto: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaseIpi": CpoTxt(NCpo) = BaseIpi: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcms": CpoTxt(NCpo) = BaseIcms: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcmsST": CpoTxt(NCpo) = BaseIcmsSt: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorContabil": CpoTxt(NCpo) = ValorContabil: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "ContabilCalcular": CpoTxt(NCpo) = "X": CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "FiscaisCalcular": CpoTxt(NCpo) = "X": CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "ValorTotal": CpoTxt(NCpo) = ValorTotal: CpoMas(NCpo) = "999999999999#.##"
    NCpo = NCpo + 1: Cpo(NCpo) = "PesoLiquido": CpoTxt(NCpo) = PesoLiquido: CpoMas(NCpo) = "99999999#.###"
    NCpo = NCpo + 1: Cpo(NCpo) = "PesoBruto": CpoTxt(NCpo) = PesoBruto: CpoMas(NCpo) = "99999999#.###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Volume": CpoTxt(NCpo) = Volume: CpoMas(NCpo) = "99999999#"
    NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TipoMovimento: CpoMas(NCpo) = "###"
    NCpo = NCpo + 1: Cpo(NCpo) = "Cfop": CpoTxt(NCpo) = Cfop: CpoMas(NCpo) = "####"
    NCpo = NCpo + 1: Cpo(NCpo) = "UsuarioCadastro": CpoTxt(NCpo) = UsuarioCadastro: CpoMas(NCpo) = "A30"
    '****************************************************************************************************************************
    '********************************************* PRODUTO 2 ********************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "FreteItem": CpoTxt(NCpo) = FreteItem: CpoMas(NCpo) = "A1"
    NCpo = NCpo + 1: Cpo(NCpo) = "DescontoItem": CpoTxt(NCpo) = DescontoItem: CpoMas(NCpo) = "A1"
    '****************************************************************************************************************************
    '********************************************* PARCELA 3 ********************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '********************************************* OBSERVACAO 4 *****************************************************************
    '****************************************************************************************************************************
    NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = Left(Observacao, 255): CpoMas(NCpo) = "A255"
    '****************************************************************************************************************************
    '********************************************* MULTIUSUARIO *****************************************************************
    '****************************************************************************************************************************
    Mult = False
10
    SQL = "SELECT * FROM VendaPedido WHERE Registro = " + MSqlStr(Registro)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Set TblCons = Nothing
        Mult = True
        Registro = CStr(Val(Registro) + 1)
        MascTip = "########": MascCpo = Registro: Mascara: Registro = MascRet
        GoTo 10
    End If
    Set TblCons = Nothing
    SQL = "INSERT INTO VendaPedido(" + Chr(13)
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
    GerouRegistro = True
    '****************************************************************************************************************************
    Return
GeraProduto:
    If GerouRegistro = False Then Return
    '****************************************************************************************************************************
    '********************************************* PRODUTO 3 ********************************************************************
    '****************************************************************************************************************************
    If Quantidade = 0 Then Return
    '****************************************************************************************************************************
    '********************************************* SERVIÇO **********************************************************************
    '****************************************************************************************************************************
    SQL = " SELECT Produto,Nome AS Descricao1,Detalhamento AS Descricao2 FROM CadServico " + Chr(13)
    SQL = SQL + " WHERE Produto = " + MSqlStr(AcProduto)
    Set TblConsServ = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsServ.EOF) Then
        '********************************************************************************************************************
        ChaveDecreto = Vinculo_DepartamentoServ(AcProduto, Data, True)
        '********************************************************************************************************************
        SQL = " SELECT IssSituacao,IssBase,IssAliquota FROM LivDepartamentoServ "
        SQL = SQL + " WHERE Chave = " + MSqlStr(ChaveDecreto)
        Set TblConsDecreto = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsDecreto.EOF) Then
            If TblConsDecreto("IssSituacao") = UCase("TR") Then
                AliquotaIss = TblConsDecreto("IssAliquota") * TblConsDecreto("IssBase") / 100
            Else
                AliquotaIss = 0
            End If
        End If
        Set TblConsDecreto = Nothing
        '********************************************************************************************************************
        SQL = "INSERT INTO VendaPedidoServ (" + Chr(13)
        SQL = SQL + "Registro" + ", " + Chr(13)
        SQL = SQL + "Produto" + ", " + Chr(13)
        SQL = SQL + "Horas" + ", " + Chr(13)
        SQL = SQL + "Quantidade" + ", " + Chr(13)
        SQL = SQL + "Unitario" + ", " + Chr(13)
        SQL = SQL + "Desconto" + ", " + Chr(13)
        SQL = SQL + "Total" + ", " + Chr(13)
        SQL = SQL + "Iss" + ", " + Chr(13)
        SQL = SQL + "Descricao1" + ", " + Chr(13)
        SQL = SQL + "Descricao2" + ", " + Chr(13)
        SQL = SQL + "Descricao3" + ", " + Chr(13)
        SQL = SQL + "Descricao4" + ", " + Chr(13)
        SQL = SQL + "Custo" + ")" + Chr(13)
        SQL = SQL + "VALUES ( " + Chr(13)
        SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                       'Registro
        SQL = SQL + MSqlStr(AcProduto) + "," + Chr(13)                      'Produto
        SQL = SQL + MSqlStr("00:00") + ", " + Chr(13)                       'Horas
        SQL = SQL + MSqlNum(1) + ", " + Chr(13)                             'Quantidade
        SQL = SQL + MSqlNum(CustoTotal / 100) + ", " + Chr(13)              'Unitario
        SQL = SQL + MSqlNum(0) + ", " + Chr(13)                             'Desconto
        SQL = SQL + MSqlNum(CustoTotal / 100) + ", " + Chr(13)              'Total
        SQL = SQL + MSqlNum(AliquotaIss) + ", " + Chr(13)                   'Iss
        SQL = SQL + MSqlStr(TblConsServ("Descricao1")) + ", " + Chr(13)     'Descricao1
        SQL = SQL + MSqlStr(TblConsServ("Descricao2")) + ", " + Chr(13)     'Descricao2
        SQL = SQL + MSqlStr("") + ", " + Chr(13)                            'Descricao3
        SQL = SQL + MSqlStr("") + ", " + Chr(13)                            'Descricao4
        SQL = SQL + MSqlStr(CustoTotal / 100) + ") " + Chr(13)              'Custo
        AbreTabela.SqlSELECT (SQL)
        '********************************************************************************************************************
        Set TblConsServ = Nothing
        '********************************************************************************************************************
    Else
        '****************************************************************************************************************************
        SQL = "SELECT Nome,Unidade,Decreto, Situacao, CustoFinal , Ipi, Icm, Departamento FROM CadProduto "
        SQL = SQL + " WHERE Codigo = " + MSqlStr(AcProduto)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If TblCons.EOF Then Return
        Nome = TblCons("Nome")
        Unidade = TblCons("Unidade")
        STributaria = TblCons("Situacao")
        Custo = CustoTotal / Quantidade / 100
        Custo = Int(CustoTotal / Quantidade + 0.5) / 100
        If Custo = 0 Then Return
        Quantidade = Int(CustoTotal / Custo * 10 + 0.5) / 1000
        CustoTotal = CustoTotal / 100
        '****************************************************************************************************************************
        SQL = "SELECT * FROM LivSTributaria WHERE Codigo = " + MSqlStr(STributaria)
        Set LivSTributaria = AbreTabela.SqlSELECT(SQL)
        If LivSTributaria("Tipo") = "ST" Then
            Cfop = Left(TxtCfop, 1) + "405"
        Else
            Cfop = TxtCfop
        End If
        Set LivSTributaria = Nothing
        '****************************************************************************************************************************
        Chave = TblCons("Decreto") + "-" + Right(LblDestinatarioDescricao, 2) + "-" + Cfop
        '****************************************************************************************************************************
        SQL = "SELECT * FROM LivDepartamento WHERE Chave = " + MSqlStr(Chave)
        If Right(Cfop, 3) = "405" Then
            ChaveGaz = TblCons("Decreto") + "-" + Right(LblDestinatarioDescricao, 2) + "-" + Left(TxtCfop, 1) + "656"
            SQL = SQL + " OR  Chave = " + AspTip + ChaveGaz + AspTip
        End If
        Set TblConsDecreto = AbreTabela.SqlSELECT(SQL)
        If Not (TblConsDecreto.EOF) Then
            Ipi = TblConsDecreto("IpiAliquota")
            Icms = TblConsDecreto("IcmsAliquota")
            BasedeCalculoIcms = TblConsDecreto("IcmsBase")
            ReducaoIcms = 100 - BasedeCalculoIcms
            If ReducaoIcms = 100 Then ReducaoIcms = 0
            BasedeCalculoIpi = TblConsDecreto("IpiBase")
        Else
            Ms = "CHAVE DO DECRETO FISCAL : " + Chave + Chr(13) + Chr(13)
            Ms = Ms + "           NÃO CADASTRADA !!!" + Chr(13) + Chr(13)
            Ms = Ms + "Entre em contato com o Depto Fiscal !!!" + Chr(13) + Chr(13)
            Ms = Ms + AcProduto + "-" + Nome
            MsgBox UCase(Ms), vbCritical, "Atenção !!!        Impossível gerar NF ..."
            '************************************************************************************************************************
            Arquivo.RollbackTrans
            '************************************************************************************************************************
            Unload Me
            Exit Sub
        End If
        Set TblConsDecreto = Nothing
        '****************************************************************************************************************************
        Ipi = MVal(Ipi)
        Icms = MVal(Icms)
        BasedeCalculoIcms = MVal(BasedeCalculoIcms)
        ReducaoIcms = MVal(ReducaoIcms)
        BasedeCalculoIpi = MVal(BasedeCalculoIpi)
        '****************************************************************************************************************************
        SQL = " INSERT INTO VendaPedidoItem(" + Chr(13)
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Produto," + Chr(13)
        SQL = SQL + " Nome," + Chr(13)
        SQL = SQL + " Unidade," + Chr(13)
        SQL = SQL + " Quantidade," + Chr(13)
        SQL = SQL + " Unitario," + Chr(13)
        SQL = SQL + " Total," + Chr(13)
        SQL = SQL + " Ipi," + Chr(13)
        SQL = SQL + " Icms," + Chr(13)
        SQL = SQL + " SegFrete," + Chr(13)
        SQL = SQL + " Desconto," + Chr(13)
        SQL = SQL + " BaseIpi," + Chr(13)
        SQL = SQL + " BaseIcms," + Chr(13)
        SQL = SQL + " Reducao," + Chr(13)
        SQL = SQL + " Volume," + Chr(13)
        SQL = SQL + " Custo," + Chr(13)
        SQL = SQL + " Pedido)" + Chr(13)
        SQL = SQL + " VALUES(" + Chr(13)
        SQL = SQL + MSqlStr(Registro) + "," + Chr(13)                                        'Registro
        SQL = SQL + MSqlStr(AcProduto) + "," + Chr(13)                                       'Produto
        SQL = SQL + MSqlStr(Nome) + "," + Chr(13)                                            'Nome
        SQL = SQL + MSqlStr(Unidade) + "," + Chr(13)                                         'Unidade
        MascTip = "99999999#.###": MascCpo = Quantidade: Mascara                             'Quantidade
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        Custo = CustoTotal / Quantidade
        Total = CustoTotal
        MascTip = "999999#.####": MascCpo = Custo: Mascara                                   'Unitario
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.##": MascCpo = Total: Mascara                                   'Total
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.##": MascCpo = Ipi: Mascara                                     'Ipi
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.##": MascCpo = Icms: Mascara                                    'Icms
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.##": MascCpo = "0": Mascara                                     'SegFrete
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.##": MascCpo = 0: Mascara                                       'Desconto
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.##": MascCpo = CustoTotal * BasedeCalculoIpi / 100: Mascara     'BaseIpi
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.##": MascCpo = CustoTotal * BasedeCalculoIcms / 100: Mascara    'BaseIcms
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.####": MascCpo = ReducaoIcms: Mascara                           'Reducao
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999#.####": MascCpo = "0": Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        MascTip = "99999999#.###": MascCpo = Custo: Mascara
        SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
        SQL = SQL + "NULL" + ")"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
    End If
    Return
GeraParcela:
    If GerouRegistro = False Then Return
    '****************************************************************************************************************************
    '********************************************* PARCELAS *********************************************************************
    '****************************************************************************************************************************
    SQL = "INSERT INTO VendaPedidoParcela (" + Chr(13)
    SQL = SQL + "Registro," + Chr(13)
    SQL = SQL + "Ordem," + Chr(13)
    SQL = SQL + "Vencimento," + Chr(13)
    SQL = SQL + "Valor," + Chr(13)
    SQL = SQL + "DescontoData," + Chr(13)
    SQL = SQL + "DescontoValor," + Chr(13)
    SQL = SQL + "Empresa, " + Chr(13)
    SQL = SQL + "Boleto, " + Chr(13)
    SQL = SQL + "Duplicata) " + Chr(13)
    SQL = SQL + "Values (" + Chr(13)
    SQL = SQL + MSqlStr(Registro) + "," + Chr(13)
    SQL = SQL + AspTip + "01" + AspTip + "," + Chr(13)
    MascTip = "##/##/####": MascCpo = DataMovimento: Mascara
    SQL = SQL + MascRetSql + "," + Chr(13)
    MascTip = "9999999#.##": MascCpo = ValorTotal / 100: Mascara
    SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
    MascTip = "##/##/####": MascCpo = DataMovimento: Mascara
    SQL = SQL + MascRetSql + "," + Chr(13)
    MascTip = "9999999#.##": MascCpo = "0": Mascara
    SQL = SQL + AspTip + MascRet + AspTip + "," + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + ","
    SQL = SQL + MSqlStr("") + ","
    SQL = SQL + MSqlStr("") + ")"
    AbreTabela.SqlSELECT (SQL)
    Return
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    '****************************************************************************************************************************
    On Error Resume Next
    Kill "C:\Linner\Out*.*"
    Kill "C:\Linner\Out*.Cup"
    '****************************************************************************************************************************
    ServerOk = ""
End Sub
