VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{0ECD9B60-23AA-11D0-B351-00A0C9055D8E}#6.0#0"; "MSHFLXGD.OCX"
Begin VB.Form FrmContBloqueio 
   Caption         =   "Encerra Atividades no Período Contábil -  [ BLOQUEIO ]"
   ClientHeight    =   6345
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11475
   Icon            =   "FrmContBloqueio.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6345
   ScaleWidth      =   11475
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11415
      _Version        =   65536
      _ExtentX        =   20135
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
      Begin VB.Frame FraLog 
         Height          =   6135
         Left            =   11160
         TabIndex        =   5
         Top             =   6000
         Width           =   11175
         Begin MSHierarchicalFlexGridLib.MSHFlexGrid GridLogs 
            Height          =   4575
            Left            =   120
            TabIndex        =   27
            Top             =   360
            Width           =   10935
            _ExtentX        =   19288
            _ExtentY        =   8070
            _Version        =   393216
            Cols            =   7
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            BeginProperty FontFixed {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            _NumberOfBands  =   1
            _Band(0).Cols   =   7
         End
         Begin VB.Frame FraSel 
            Height          =   1065
            Left            =   6280
            TabIndex        =   6
            Top             =   4920
            Width           =   4785
            Begin VB.TextBox TxtDataMax 
               Alignment       =   2  'Center
               ForeColor       =   &H00000000&
               Height          =   315
               Left            =   1440
               MaxLength       =   7
               TabIndex        =   2
               Top             =   600
               Width           =   1600
            End
            Begin VB.CommandButton CmdEncerra 
               Height          =   480
               Left            =   4080
               Picture         =   "FrmContBloqueio.frx":08CA
               Style           =   1  'Graphical
               TabIndex        =   25
               ToolTipText     =   "Sair da consulta de Log"
               Top             =   240
               Width           =   540
            End
            Begin VB.CommandButton CmdConsulta 
               Height          =   480
               Left            =   3480
               Picture         =   "FrmContBloqueio.frx":0BD4
               Style           =   1  'Graphical
               TabIndex        =   3
               ToolTipText     =   "Iniciar Pesquisa de Log"
               Top             =   240
               Width           =   540
            End
            Begin VB.TextBox TxtDataMin 
               Alignment       =   2  'Center
               ForeColor       =   &H00000000&
               Height          =   315
               Left            =   1440
               MaxLength       =   7
               TabIndex        =   1
               Top             =   300
               Width           =   1600
            End
            Begin VB.Label Label3 
               AutoSize        =   -1  'True
               Caption         =   "Período Final :"
               Height          =   195
               Left            =   75
               TabIndex        =   26
               Top             =   600
               Width           =   1035
            End
            Begin VB.Label Label2 
               AutoSize        =   -1  'True
               Caption         =   "Período Inicial :"
               Height          =   195
               Left            =   75
               TabIndex        =   7
               Top             =   300
               Width           =   1110
            End
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H00000000&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "OCORRÊNCIAS DE ATIVIDADES NOS ENCERRAMENTOS CONTÁBEIS"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H0000FFFF&
            Height          =   255
            Left            =   120
            TabIndex        =   8
            Top             =   120
            Width           =   10935
         End
      End
      Begin VB.Frame Frame2 
         Height          =   3500
         Left            =   6570
         TabIndex        =   15
         Top             =   200
         Width           =   4700
         Begin VB.PictureBox CmdTodosEmpresa 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   2190
            Picture         =   "FrmContBloqueio.frx":149E
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   19
            ToolTipText     =   "Selecionar Todos"
            Top             =   1470
            Width           =   300
         End
         Begin VB.PictureBox CmdNenhumEmpresa 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   2190
            Picture         =   "FrmContBloqueio.frx":1668
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   18
            ToolTipText     =   "RemoverTodos da Seleção"
            Top             =   1770
            Width           =   300
         End
         Begin VB.ListBox ListaEmpresaSelecionado 
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2790
            Left            =   2550
            Sorted          =   -1  'True
            TabIndex        =   17
            Top             =   495
            Width           =   2050
         End
         Begin VB.ListBox ListaEmpresa 
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2790
            Left            =   60
            Sorted          =   -1  'True
            TabIndex        =   16
            Top             =   495
            Width           =   2050
         End
         Begin VB.Label Label9 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   2550
            TabIndex        =   21
            Top             =   240
            Width           =   2055
         End
         Begin VB.Label Label8 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   60
            TabIndex        =   20
            Top             =   240
            Width           =   2055
         End
      End
      Begin VB.Frame Frame1 
         ForeColor       =   &H000000C0&
         Height          =   885
         Left            =   180
         TabIndex        =   11
         Top             =   3960
         Width           =   11115
         Begin VB.TextBox TxtData 
            Alignment       =   2  'Center
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000000&
            Height          =   390
            Left            =   3000
            MaxLength       =   10
            TabIndex        =   4
            Top             =   300
            Width           =   1845
         End
         Begin Threed.SSCommand CmdLibera 
            Height          =   735
            Left            =   9000
            TabIndex        =   12
            ToolTipText     =   "Libera Movimentos para Manutenção"
            Top             =   120
            Width           =   975
            _Version        =   65536
            _ExtentX        =   1720
            _ExtentY        =   1296
            _StockProps     =   78
            Picture         =   "FrmContBloqueio.frx":1832
         End
         Begin Threed.SSCommand CmdLog 
            Height          =   735
            Left            =   10080
            TabIndex        =   13
            ToolTipText     =   "Pesquisa Logs de Ocorrencias do Sistema"
            Top             =   120
            Width           =   975
            _Version        =   65536
            _ExtentX        =   1720
            _ExtentY        =   1296
            _StockProps     =   78
            Picture         =   "FrmContBloqueio.frx":1FC8
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Encerrar Período - Mês/Ano :"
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
            Left            =   120
            TabIndex        =   14
            Top             =   360
            Width           =   2730
         End
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Cancelar"
         Height          =   1000
         Left            =   6630
         Picture         =   "FrmContBloqueio.frx":274E
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   5160
         Width           =   4000
      End
      Begin VB.CommandButton CmdOK 
         Caption         =   "&Confirma"
         Height          =   1000
         Left            =   960
         Picture         =   "FrmContBloqueio.frx":3018
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   5160
         Width           =   4000
      End
      Begin Threed.SSFrame FraCod 
         Height          =   3495
         Left            =   120
         TabIndex        =   22
         Top             =   240
         Width           =   6330
         _Version        =   65536
         _ExtentX        =   11165
         _ExtentY        =   6174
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
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   48
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   1215
            Left            =   120
            TabIndex        =   24
            Top             =   2160
            Width           =   5985
         End
         Begin VB.Label LblMns 
            Alignment       =   2  'Center
            Caption         =   $"FrmContBloqueio.frx":38E2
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
            Height          =   1095
            Left            =   300
            TabIndex        =   23
            Top             =   2280
            Width           =   5715
         End
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   1890
            Left            =   2070
            Picture         =   "FrmContBloqueio.frx":3980
            Stretch         =   -1  'True
            Top             =   210
            Width           =   2100
         End
      End
   End
End
Attribute VB_Name = "FrmContBloqueio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    TxtData = Format(CDate(TblWorkEmp("Data") + A), "MM/YYYY")
    '****************************************************************************************************************************
    LblMsn.Visible = False
    LblMns.Visible = True
    '****************************************************************************************************************************
    Me.Show
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CadEmpresa ORDER BY Codigo"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
    '****************************************************************************************************************************
    FraLog.Left = 11040
    FraLog.Top = 11175
    FraLog.Visible = False
    '****************************************************************************************************************************
    DataIni = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    For A = 1 To 31
        If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
        MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
    Next A
    MascTip = "##/####": MascCpo = MaxData: Mascara: DataFin = MascRet
    TxtDataMin = Format(DataIni, "MM/YYYY")
    TxtDataMax = Format(DataFin, "MM/YYYY")
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CmdLog_Click()
    FraLog.Visible = True
    FraLog.Left = 120
    FraLog.Top = 120
    TxtDataMin.SetFocus
End Sub
Private Sub ListaEmpresa_DblClick()
    Lista = ListaEmpresa
    Posicao = ListaEmpresa.ListIndex
    If Lista = "" Then Exit Sub
    ListaEmpresaSelecionado.AddItem (Lista)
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
    If Posicao > ListaEmpresa.ListCount - 1 Then Posicao = ListaEmpresa.ListCount - 1
    ListaEmpresa.ListIndex = Posicao
    ListaEmpresa.SetFocus
End Sub
Private Sub ListaEmpresaSelecionado_DblClick()
    Posicao = ListaEmpresaSelecionado.ListIndex
    Lista = ListaEmpresaSelecionado
    If Lista = "" Then Exit Sub
    ListaEmpresa.AddItem (Lista)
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
    If Posicao > ListaEmpresaSelecionado.ListCount - 1 Then Posicao = ListaEmpresaSelecionado.ListCount - 1
    ListaEmpresaSelecionado.ListIndex = Posicao
    ListaEmpresaSelecionado.SetFocus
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
Private Sub CmdOK_Click()
    If ListaEmpresaSelecionado.ListCount = 0 Then
        Me.Hide
        MsgBox "Selecione pelo menos uma Empresa ...", vbExclamation, "Atenção"
        Me.Show
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    MsgSair = MsgBox("Deseja realmente encerrar os movimentos lançados na" + Chr(13) + Chr(13) + "Contabilidade no Período de : " + TxtData + " ?", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção!")
    If MsgSair = vbYes Then
       Screen.MousePointer = vbHourglass
       '****************************************************************************************************************************
       DoEvents
       '****************************************************************************************************************************
       For A = 0 To ListaEmpresaSelecionado.ListCount - 1
            SQL = "DELETE ContFechaSuperus " + Chr(13)
            SQL = SQL + " WHERE  " + Chr(13)
            SQL = SQL + " Empresa ="
            SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2)) + Chr(13)
            SQL = SQL + " AND  " + Chr(13)
            SQL = SQL + " MesAno =" + MSqlStr(Format(TxtData, "MMYYYY")) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
       Next A
       '****************************************************************************************************************************
       For A = 0 To ListaEmpresaSelecionado.ListCount - 1
            SQL = "INSERT INTO ContFechaSuperus (" + Chr(13)
            SQL = SQL + "Empresa" + "," + Chr(13)
            SQL = SQL + "MesAno)" + " Values (" + Chr(13)
            SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2)) + "," + Chr(13)
            SQL = SQL + MSqlStr(Format(TxtData, "MMYYYY")) + Chr(13)
            SQL = SQL + ")"
            AbreTabela.SqlSELECT (SQL)
            ' PROCESSO - #202820 - Verificado que o fechamento contábil para faturamento estava com meses em aberto (período 2011).    Posterior a isso, o vieira efetuou a importação no linner normalmente. - Eliminado Rotina de Fechamento do Superus

'            '***********************************************************************************************************************
'            SQL = " INSERT INTO " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
'            SQL = SQL + " SELECT " + Chr(13)
'            SQL = SQL + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL_SEQ.NEXTVAL," + Chr(13)
'            SQL = SQL + MSqlDat(MDataPri(TxtData)) + "," + Chr(13)
'            SQL = SQL + MSqlDat(MDataUlt(TxtData)) + "," + Chr(13)
'            SQL = SQL + "'C'," + Chr(13)
'            SQL = SQL + MSqlNum(9999999) + "," + Chr(13)
'            SQL = SQL + MSqlNum(Left(ListaEmpresaSelecionado.List(A), 2)) + "," + Chr(13)
'            SQL = SQL + MSqlDat(Date) + "," + Chr(13)
'            SQL = SQL + "'S'," + Chr(13)
'            SQL = SQL + "NULL" + Chr(13)
'            SQL = SQL + " FROM DUAL" + Chr(13)
'            AbreTabela.SqlSELECT (SQL)
'            '***********************************************************************************************************************
'            SQL = " INSERT INTO " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
'            SQL = SQL + " SELECT " + Chr(13)
'            SQL = SQL + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL_SEQ.NEXTVAL," + Chr(13)
'            SQL = SQL + MSqlDat(MDataPri(TxtData)) + "," + Chr(13)
'            SQL = SQL + MSqlDat(MDataUlt(TxtData)) + "," + Chr(13)
'            SQL = SQL + "'C'," + Chr(13)
'            SQL = SQL + MSqlNum(9999999) + "," + Chr(13)
'            SQL = SQL + MSqlNum(Left(ListaEmpresaSelecionado.List(A), 2)) + "," + Chr(13)
'            SQL = SQL + MSqlDat(Date) + "," + Chr(13)
'            SQL = SQL + "'F'," + Chr(13)
'            SQL = SQL + "NULL" + Chr(13)
'            SQL = SQL + " FROM DUAL" + Chr(13)
'            AbreTabela.SqlSELECT (SQL)
'            '***********************************************************************************************************************
'            SQL = " INSERT INTO " + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL" + Link + Chr(13)
'            SQL = SQL + " SELECT " + Chr(13)
'            SQL = SQL + CaminhoSistemaTerceiros + ".FECHAMENTO_FISCAL_CONTABIL_SEQ.NEXTVAL," + Chr(13)
'            SQL = SQL + MSqlDat(MDataPri(TxtData)) + "," + Chr(13)
'            SQL = SQL + MSqlDat(MDataUlt(TxtData)) + "," + Chr(13)
'            SQL = SQL + "'C'," + Chr(13)
'            SQL = SQL + MSqlNum(9999999) + "," + Chr(13)
'            SQL = SQL + MSqlNum(Left(ListaEmpresaSelecionado.List(A), 2)) + "," + Chr(13)
'            SQL = SQL + MSqlDat(Date) + "," + Chr(13)
'            SQL = SQL + "'E'," + Chr(13)
'            SQL = SQL + "NULL" + Chr(13)
'            SQL = SQL + " FROM DUAL" + Chr(13)
'            AbreTabela.SqlSELECT (SQL)
        Next A
        '****************************************************************************************************************************
        '*************************************** GRAVA OCOR_CONTBLOQUEIO ************************************************************
        '****************************************************************************************************************************
        HisEmpresa = ""
        For A = 0 To ListaEmpresaSelecionado.ListCount - 1
            HisEmpresa = HisEmpresa + " " + Mid(ListaEmpresaSelecionado.List(A), 1, 2)
        Next A
        '**********************************************************************************************************************************
        SQL = " INSERT INTO OCOR_CONTBLOQUEIO" + Chr(13)
        SQL = SQL + " (Data,Hora,Usuario,Maquina,MesAno,Ocorrencia)" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + " SYSDATE," + Chr(13)
        SQL = SQL + " " + MSqlStr(CStr(Time)) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioOracle) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioMachine) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(Format(TxtData, "MMYYYY")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr("BLOQUEIO CONTABIL NO MES : " + Format(TxtData, "MM/YYYY") + " EMPRESA:" + HisEmpresa) + ")"
        AbreTabela.SqlSELECT (SQL)
        '**********************************************************************************************************************************
        DoEvents
        Screen.MousePointer = 0
        MsgBox "Bloqueio Concluído...", vbInformation, "Mensagem..."
        Unload Me
    End If
End Sub
Private Sub CmdLibera_Click()
    If ListaEmpresaSelecionado.ListCount = 0 Then
        Me.Hide
        MsgBox "Selecione pelo menos uma Empresa ...", vbExclamation, "Atenção"
        Me.Show
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    MsgSair = MsgBox("Deseja realmente liberar os movimentos lançados na" + Chr(13) + Chr(13) + "Contabilidade no Período de : " + TxtData + " ?", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção!")
    If MsgSair = vbYes Then
       Screen.MousePointer = vbHourglass
       '****************************************************************************************************************************
        DoEvents
        '****************************************************************************************************************************
        '*************************************** GRAVA OCOR_CONTBLOQUEIO ************************************************************
        '****************************************************************************************************************************
        HisEmpresa = ""
        For A = 0 To ListaEmpresaSelecionado.ListCount - 1
            HisEmpresa = HisEmpresa + " " + Mid(ListaEmpresaSelecionado.List(A), 1, 2)
        Next A
        '**********************************************************************************************************************************
        SQL = " INSERT INTO OCOR_CONTBLOQUEIO" + Chr(13)
        SQL = SQL + " (Data,Hora,Usuario,Maquina,MesAno,Ocorrencia)" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + " SYSDATE," + Chr(13)
        SQL = SQL + " " + MSqlStr(CStr(Time)) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioOracle) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(UsuarioMachine) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr(Format(TxtData, "MMYYYY")) + "," + Chr(13)
        SQL = SQL + " " + MSqlStr("LIBERACAO CONTABIL NO MES : " + Format(TxtData, "MM/YYYY") + " EMPRESA:" + HisEmpresa) + ")"
        AbreTabela.SqlSELECT (SQL)
        '**********************************************************************************************************************************
        '****************************************************************************************************************************
        For A = 0 To ListaEmpresaSelecionado.ListCount - 1
            SQL = "DELETE ContFechaSuperus " + Chr(13)
            SQL = SQL + " WHERE  " + Chr(13)
            SQL = SQL + " Empresa ="
            SQL = SQL + MSqlStr(Left(ListaEmpresaSelecionado.List(A), 2)) + Chr(13)
            SQL = SQL + " AND  " + Chr(13)
            SQL = SQL + " MesAno =" + MSqlStr(Format(TxtData, "MMYYYY")) + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        Next A
        Screen.MousePointer = 0
        MsgBox "Liberação Efetuada com Sucesso...", vbInformation, "Mensagem..."
        Unload Me
    End If
End Sub
Private Sub CmdConsulta_Click()
    Close #100
    Arq = "C:\LINNER\BLQ_Log.Txt"
    Open Arq For Output As #100
    '****************************************************************************************************************************
    DoEvents
    '****************************************************************************************************************************
    SQL = "SELECT  TO_CHAR(Data, 'DD/MM/YYYY') AS Data " + Chr(13)
    SQL = SQL + " ,Hora" + Chr(13)
    SQL = SQL + " ,Usuario" + Chr(13)
    SQL = SQL + " ,Maquina" + Chr(13)
    SQL = SQL + " ,SUBSTR(MesAno,1,2) || '/' || SUBSTR(MesAno,3,4) AS MesAno" + Chr(13)
    SQL = SQL + " ,Ocorrencia" + Chr(13)
    SQL = SQL + " FROM "
    SQL = SQL + " Ocor_ContBloqueio" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " MesAno BETWEEN " + MSqlStr(Format(TxtDataMin, "MMYYYY")) + " AND " + MSqlStr(Format(TxtDataMax, "MMYYYY")) + Chr(13)
    SQL = SQL + " ORDER BY Data,Hora Desc"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '*************************************************************************************************************************************
    GridLogs.Clear
    GridLogs.ColWidth(0) = 200
    GridLogs.ColWidth(1) = 900
    GridLogs.ColWidth(2) = 800
    GridLogs.ColWidth(3) = 1300
    GridLogs.ColWidth(4) = 2300
    GridLogs.ColWidth(5) = 800
    GridLogs.ColWidth(6) = 5000
    '*************************************************************************************************************************************
    Set GridLogs.DataSource = TblCons
    GridLogs.Refresh
    '*************************************************************************************************************************************
    Set TblCons = Nothing
    Set GridLogs.DataSource = Nothing
End Sub
Private Sub TxtData_GotFocus()
    TxtData.SelStart = 0
    TxtData.SelLength = Len(TxtData)
End Sub
Private Sub TxtData_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtData_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtData_LostFocus()
    If TxtData <> "" Then
        MascTip = "##/####": MascCpo = TxtData: Mascara: TxtData = MascRet
    End If
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) AS OK" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ContLancamentoAlterado" + Chr(13)
    SQL = SQL + " WHERE" + Chr(13)
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If TblCons("OK") <> 0 Then
        MDIForm1.CmdContAjuste.Picture = MDIForm1.ImgNao
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub TxtDataMin_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDataMin.SelStart = 0
    TxtDataMin.SelLength = Len(TxtDataMin)
    TxtDataMin.BackColor = &H80000016
End Sub
Private Sub TxtDataMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMin_LostFocus()
    MensStatusBar ""
    If Len(TxtDataMin) <> 0 Then
        TxtDataMin = MFormat(TxtDataMin, "##/####")
        GridLogs.Clear
        GridLogs.Rows = 2
    End If
    TxtDataMin.BackColor = &H80000005
End Sub
Private Sub TxtDataMax_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDataMax.SelStart = 0
    TxtDataMax.SelLength = Len(TxtDataMax)
    TxtDataMax.BackColor = &H80000016
End Sub
Private Sub TxtDataMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMax_LostFocus()
    MensStatusBar ""
    If Len(TxtDataMax) <> 0 Then
        TxtDataMax = MFormat(TxtDataMax, "##/####")
        GridLogs.Clear
        GridLogs.Rows = 2
    End If
    TxtDataMax.BackColor = &H80000005
End Sub
Private Sub CmdEncerra_Click()
    FraLog.Left = 11040
    FraLog.Top = 11175
    FraLog.Visible = False
End Sub
