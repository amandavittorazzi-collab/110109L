VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmContFaturamentoRel 
   Caption         =   "Faturamento Anual"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11475
   Icon            =   "FrmContFaturamentoRel.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin Threed.SSFrame SSFrame1 
      Height          =   6345
      Left            =   60
      TabIndex        =   0
      Top             =   30
      Width           =   11415
      _Version        =   65536
      _ExtentX        =   20135
      _ExtentY        =   11192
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
      Begin VB.TextBox TxtConta 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   5730
         TabIndex        =   5
         Top             =   4260
         Width           =   2535
      End
      Begin VB.ListBox Lista 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2790
         Left            =   2910
         Sorted          =   -1  'True
         TabIndex        =   3
         ToolTipText     =   "Duplo Click para Excluir"
         Top             =   1230
         Width           =   5355
      End
      Begin VB.CommandButton CmdOK 
         Caption         =   "&Imprimir"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   840
         Picture         =   "FrmContFaturamentoRel.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   5160
         Width           =   4000
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Sair"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1000
         Left            =   6510
         Picture         =   "FrmContFaturamentoRel.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   5190
         Width           =   4000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   30
         Top             =   5790
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackColor       =   &H8000000D&
         Caption         =   "CONTA DE FATURAMENTO"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   255
         Left            =   2940
         TabIndex        =   6
         Top             =   1020
         Width           =   5295
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Conta de Faturamento :"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   2910
         TabIndex        =   4
         Top             =   4320
         Width           =   1680
      End
   End
End
Attribute VB_Name = "FrmContFaturamentoRel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim TblCons2 As Recordset

Private Sub Form_Load()
    ServerOk = "OK"
    AjusteAutomatico = False
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    CarregaLista
End Sub
Private Sub CarregaLista()
    SQL = " SELECT * FROM ContFaturamentoCta" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            SQL = "SELECT * FROM ContPlano " + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Classificacao = " + MSqlStr(TblCons("Classificacao"))
            Set TblConsCta = AbreTabela.SqlSELECT(SQL)
            Ms = TblCons("Classificacao") + " " + TblConsCta("Descricao")
            Lista.AddItem (Ms)
            Set TblConsCta = Nothing
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
End Sub
Private Sub Lista_GotFocus()
    TxtConta = " "
End Sub
Private Sub Lista_DblClick()
    SQL = " DELETE ContFaturamentoCta" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Classificacao = " + MSqlStr(MLeft(Lista.List(Lista.ListIndex), " "))
    AbreTabela.SqlSELECT (SQL)
    Lista.RemoveItem (Lista.ListIndex)
End Sub
Private Sub TxtConta_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtConta.SelStart = 0
    TxtConta.SelLength = Len(TxtConta)
    TxtConta.BackColor = &H80000016
End Sub
Private Sub TxtConta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtConta = ""
        Transfer = "Classificacao"
        FocoPoint = True
        Set Foco = Me.TxtConta
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtConta_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Lista.SetFocus
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtConta_LostFocus()
    MensStatusBar ""
    TxtConta.BackColor = &H80000005
    If Len(Trim(TxtConta)) <> 0 Then
            SQL = "SELECT * FROM ContPlano " + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND   Classificacao = " + MSqlStr(Trim(MLeftSt(TxtConta, 6)))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                Set TblCons = Nothing
                MsgBox " Grupo " + MStr(Trim(MLeftSt(TxtConta, 6))) + " da Classificação da Conta de Faturamento Não Cadastrada", vbExclamation, "Atenção"
                TxtConta.SetFocus
                Exit Sub
            Else
                
                SQL = "SELECT * FROM ContFaturamentoCta " + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   Classificacao = " + MSqlStr(Trim(MLeftSt(TxtConta, 6)))
                Set TblCons2 = AbreTabela.SqlSELECT(SQL)
                
                If TblCons2.EOF Then
                    SQL = " INSERT INTO ContFaturamentoCta(Empresa,Classificacao) VALUES (" + Chr(13)
                    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(Trim(MLeftSt(TxtConta, 6))) + ")"
                    AbreTabela.SqlSELECT (SQL)
                    Ms = Trim(MLeftSt(TxtConta, 6)) + " " + TblCons("Descricao")
                    Lista.AddItem (Ms)
                Else
                    Set TblCons2 = Nothing
                    MsgBox " Grupo " + MStr(Trim(MLeftSt(TxtConta, 6))) + " da Classificação da Conta já Cadastrada para apuração de Faturamento, Verifique!", vbExclamation, "Atenção"
                    TxtConta.SetFocus
                    Exit Sub
                End If
            End If
            Set TblCons = Nothing
    End If
    
End Sub
Private Sub CmdOk_Click()

    If Lista.ListCount = 0 Then
        Me.Hide
        MsgBox "Selecione ao menos uma Conta de Faturamento ...", vbExclamation, "Atenção"
        Me.Show
        TxtConta.SetFocus
        Exit Sub
    End If

    Screen.MousePointer = vbHourglass
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContFaturamentoRel"
    AbreTabela.SqlSELECT (SQL)
    '----------------------------------------------------------------------------------------------------------
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContFaturamentoRel" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " AS  " + Chr(13)
    SQL = SQL + " SELECT * FROM ContFaturamento WHERE 1 = 2"
    AbreTabela.SqlSELECT (SQL)
    '----------------------------------------------------------------------------------------------------------
    Dim Mes(12) As String
    Dim Valor(12) As Double
    MesAno = Format(TblWorkEmp("Data"), "MMYY")
    For A = 12 To 1 Step -1
        SQL = " SELECT SUM(Credito) AS Valor " + Chr(13)
        SQL = SQL + " FROM ContPlanoSaldo " + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   MesAno = " + MSqlStr(MesAno) + Chr(13)
        SQL = SQL + " AND   Elementar = " + MSqlStr("E") + Chr(13)
        SQL = SQL + " AND  (" + Chr(13)
        For B = 0 To Lista.ListCount - 1
          Clas = MLeft(Lista.List(B), " ")
          If B = 0 Then
             SQL = SQL + "          "
          Else
             SQL = SQL + "       OR "
          End If
          SQL = SQL + " SUBSTR(Classificacao,1," + CStr(Len(Clas)) + ") = " + MSqlStr(Clas) + Chr(13)
        Next B
        SQL = SQL + "      )"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Mes(A) = Left(MesAno, 2) + "/20" + Right(MesAno, 2)
        Valor(A) = MVal(TblCons("Valor"))
        Set TblCons = Nothing
        MesAno = MDataAnt(MesAno)
    Next A
    '----------------------------------------------------------------------------------------------------------
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContFaturamentoRel" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + ","
    For A = 1 To 12
        SQL = SQL + " " + MSqlStr(Mes(A)) + ","
    Next A
    For A = 1 To 11
        SQL = SQL + " " + MSqlNum(Valor(A)) + ","
    Next A
    SQL = SQL + " " + MSqlNum(Valor(A)) + " FROM DUAL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio ..."
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Rpt = "ContFaturamento.Rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContFaturamento.rpt") Then Sql_ContFaturamento
    '****************************************************************************************************************************
    Imprimir.SQLQuery = SQL
    '*****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '*****************************************************************************************************************************
    Me.Caption = Titulo
    '*****************************************************************************************************************************
End Sub
'********************************************************************************************************************************
Private Sub Sql_ContFaturamento()
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "     ContFaturamentoRel.Mes01," + Chr(13)
    SQL = SQL + "     ContFaturamentoRel.Mes02," + Chr(13)
    SQL = SQL + "     ContFaturamentoRel.Mes03," + Chr(13)
    SQL = SQL + "     ContFaturamentoRel.Mes04," + Chr(13)
    SQL = SQL + "     ContFaturamentoRel.Mes05," + Chr(13)
    SQL = SQL + "     ContFaturamentoRel.Mes06," + Chr(13)
    SQL = SQL + "     ContFaturamentoRel.Mes07," + Chr(13)
    SQL = SQL + "     ContFaturamentoRel.Mes08," + Chr(13)
    SQL = SQL + "     ContFaturamentoRel.Mes09," + Chr(13)
    SQL = SQL + "     ContFaturamentoRel.Mes10," + Chr(13)
    SQL = SQL + "     ContFaturamentoRel.Mes11," + Chr(13)
    SQL = SQL + "     ContFaturamentoRel.Mes12," + Chr(13)
    SQL = SQL + "     ContFaturamentoRel.Valor01," + Chr(13)
    SQL = SQL + "     ContFaturamentoRel.Valor02," + Chr(13)
    SQL = SQL + "     ContFaturamentoRel.Valor03," + Chr(13)
    SQL = SQL + "     ContFaturamentoRel.Valor04," + Chr(13)
    SQL = SQL + "     ContFaturamentoRel.Valor05," + Chr(13)
    SQL = SQL + "     ContFaturamentoRel.Valor06," + Chr(13)
    SQL = SQL + "     ContFaturamentoRel.Valor07," + Chr(13)
    SQL = SQL + "     ContFaturamentoRel.Valor08," + Chr(13)
    SQL = SQL + "     ContFaturamentoRel.Valor09," + Chr(13)
    SQL = SQL + "     ContFaturamentoRel.Valor10," + Chr(13)
    SQL = SQL + "     ContFaturamentoRel.Valor11," + Chr(13)
    SQL = SQL + "     ContFaturamentoRel.Valor12," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     ContContador.Contabilista," + Chr(13)
    SQL = SQL + "     ContContador.Crc," + Chr(13)
    SQL = SQL + "     ContContador.NomeDiretoR," + Chr(13)
    SQL = SQL + "     ContContador.CpfDiretoR" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContFaturamentoRel ContFaturamentoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".ContContador ContContador" + Chr(13)
    SQL = SQL + " WHERE ContFaturamentoRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   ContFaturamentoRel.Empresa = ContContador.Empresa" + Chr(13)
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub



