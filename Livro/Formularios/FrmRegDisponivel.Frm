VERSION 5.00
Begin VB.Form FrmRegDisponivel 
   Caption         =   "Registros Disponiveis para Cadastros e Tabelas"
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
   Icon            =   "FrmRegDisponivel.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6255
      Left            =   0
      TabIndex        =   0
      Top             =   60
      Width           =   11415
      Begin VB.CommandButton CmdClass 
         Caption         =   "       &Mudar a       Classificação"
         Height          =   1350
         Left            =   6960
         Picture         =   "FrmRegDisponivel.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Reclassificar"
         Top             =   4850
         Width           =   2200
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "                  &Sair                                               "
         Height          =   1350
         Left            =   9240
         Picture         =   "FrmRegDisponivel.frx":1194
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "Sair"
         Top             =   4850
         Width           =   2000
      End
      Begin VB.CommandButton CmdOk 
         Caption         =   "         &Excluir os         Marcados"
         Height          =   1350
         Left            =   4680
         Picture         =   "FrmRegDisponivel.frx":149E
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Exlcuir"
         Top             =   4850
         Width           =   2200
      End
      Begin VB.ListBox ListaTabela 
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3840
         Left            =   150
         Style           =   1  'Checkbox
         TabIndex        =   1
         ToolTipText     =   "Marcar para Reiniciar"
         Top             =   540
         Width           =   11110
      End
      Begin VB.Label LblOrdem 
         Alignment       =   2  'Center
         BackColor       =   &H000000FF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000FFFF&
         Height          =   300
         Left            =   4710
         TabIndex        =   6
         Top             =   4500
         Width           =   6525
      End
      Begin VB.Image Image2 
         Height          =   1695
         Left            =   2430
         Picture         =   "FrmRegDisponivel.frx":1D68
         Stretch         =   -1  'True
         ToolTipText     =   "Refresh"
         Top             =   4500
         Width           =   2205
      End
      Begin VB.Label Label1 
         BackColor       =   &H8000000D&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "  TABELAS                     EE  CÓD.  COUNT  TAM    ULTIMOS   EMPREG      REFRESH"
         BeginProperty Font 
            Name            =   "Lucida Console"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H8000000E&
         Height          =   285
         Left            =   150
         TabIndex        =   5
         Top             =   270
         Width           =   11110
      End
      Begin VB.Image Image1 
         Height          =   1695
         Left            =   180
         Picture         =   "FrmRegDisponivel.frx":40A8
         Stretch         =   -1  'True
         ToolTipText     =   "Atualizar "
         Top             =   4500
         Width           =   2200
      End
   End
End
Attribute VB_Name = "FrmRegDisponivel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Ordem As String
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    DoEvents
    Ordem = "Tabela,Empresa"
    CarregaLista
End Sub
Private Sub Image1_Click()
    CarregaLista
End Sub
Private Sub Image2_Click()
    On Error Resume Next
    FrmAnalisarDisp.Show , vbModal
    DoEvents
    CarregaLista
End Sub
Private Sub CmdClass_Click()
    '****************************************************************************************************************************
    If Ordem = "Tabela,Empresa" Then
       Ordem = "Empresa,Tabela"
       CarregaLista
       Exit Sub
    End If
    '****************************************************************************************************************************
    If Ordem = "Empresa,Tabela" Then
       Ordem = "Registro"
       CarregaLista
       Exit Sub
    End If
    '****************************************************************************************************************************
    If Ordem = "Registro" Then
       Ordem = "DatRefresh"
       CarregaLista
       Exit Sub
    End If
    '****************************************************************************************************************************
    If Ordem = "DatRefresh" Then
       Ordem = "Tabela,Empresa"
       CarregaLista
       Exit Sub
    End If
    '****************************************************************************************************************************
End Sub
Private Sub CarregaLista()
    Image1.Enabled = False
    Image2.Enabled = False
    CmdClass.Enabled = False
    CmdOK.Enabled = False
    CmdCancel.Enabled = False
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    If UsuarioOracle = CaminhoOracle Then
       PSql = "ANALYZE TABLE RegDispTabOk ESTIMATE STATISTICS SAMPLE 30 PERCENT"
       AbreTabela.SqlSELECT (PSql)
    End If
    '****************************************************************************************************************************
    LblOrdem = " CLASSIFICAÇÃO : " + UCase(Ordem)
    ListaTabela.Clear
    DoEvents
    SQL = " SELECT * FROM RegDispTab ORDER BY " + Ordem
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            Registro = TblCons("Registro")
            Tabela = TblCons("Tabela")
            Empresa = MFormat(MNull(TblCons("Empresa")), "##")
            SQL = " SELECT COUNT(*) FROM RegDispTabOk  WHERE Registro = " + MSqlStr(Registro)
            Set TblConsReg = AbreTabela.SqlSELECT(SQL)
            If IsNull(TblCons("DatRefresh")) Then
               DatRefresh = "00/00/0000  00:00:00"
            Else
               DatRefresh = Format(TblCons("DatRefresh"), "DD/MM/YYYY") + "  " + Format(TblCons("DatRefresh"), "HH:MM:SS")
            End If
            Final = Left(TblCons("Final") + Space(10), 10)
            If IsNull(TblCons("EmpReg")) Then
               EmpReg = "N"
            Else
               EmpReg = TblCons("EmpReg")
            End If
            ListaTabela.AddItem (Left(Tabela + Space(30), 30) + "  " + Empresa + "  " + TblCons("Registro") + "   " + MFormat(TblConsReg(0), "999999#") + MFormat(TblCons("Tamanho"), "9999#") + "    " + Final + "     " + EmpReg + "     " + DatRefresh)
            Set TblConsReg = Nothing
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    ListaTabela.ListIndex = -1
    '****************************************************************************************************************************
    Image1.Enabled = True
    Image2.Enabled = True
    CmdClass.Enabled = True
    CmdOK.Enabled = True
    CmdCancel.Enabled = True
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CmdOk_Click()
    Screen.MousePointer = vbHourglass
    For A = 0 To ListaTabela.ListCount - 1
        If ListaTabela.Selected(A) = True Then
            '***************************************************************************
            Registro = Mid(ListaTabela.List(A), 37, 4)
            '***************************************************************************
            SQL = " DELETE RegDispTabOk WHERE Registro = " + MSqlStr(Registro)
            AbreTabela.SqlSELECT (SQL)
            '***************************************************************************
            SQL = " DELETE RegDispTab WHERE Registro = " + MSqlStr(Registro)
            AbreTabela.SqlSELECT (SQL)
            '***************************************************************************
        End If
    Next A
    CarregaLista
    Screen.MousePointer = 0
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
