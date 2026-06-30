VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmContDlpa 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "DLPA (Demonstrativo de Lucros ou Prejuizos Acumulados)"
   ClientHeight    =   6315
   ClientLeft      =   105
   ClientTop       =   435
   ClientWidth     =   11355
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmContDlpa.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6315
   ScaleWidth      =   11355
   Begin VB.Frame FraPrincipal 
      Height          =   6345
      Left            =   0
      TabIndex        =   0
      Top             =   -60
      Width           =   11385
      Begin VB.CommandButton CmdDesign 
         Height          =   345
         Index           =   3
         Left            =   10745
         Picture         =   "FrmContDlpa.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   43
         ToolTipText     =   "Sair"
         Top             =   5940
         Width           =   315
      End
      Begin VB.CommandButton CmdDesign 
         Height          =   345
         Index           =   2
         Left            =   10430
         Picture         =   "FrmContDlpa.frx":0E54
         Style           =   1  'Graphical
         TabIndex        =   42
         ToolTipText     =   "Relatório"
         Top             =   5940
         Width           =   315
      End
      Begin VB.Frame FraOpcao 
         BorderStyle     =   0  'None
         Height          =   200
         Left            =   90
         TabIndex        =   36
         Top             =   6050
         Width           =   4100
         Begin VB.OptionButton OptSel 
            Caption         =   "Linha"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   240
            Index           =   0
            Left            =   150
            TabIndex        =   39
            Top             =   0
            Value           =   -1  'True
            Width           =   1000
         End
         Begin VB.OptionButton OptSel 
            Caption         =   "Coluna"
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
            Index           =   1
            Left            =   1400
            TabIndex        =   38
            Top             =   0
            Width           =   1200
         End
         Begin VB.OptionButton OptSel 
            Caption         =   "Contas"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H0000C000&
            Height          =   240
            Index           =   2
            Left            =   2900
            TabIndex        =   37
            Top             =   0
            Width           =   1000
         End
      End
      Begin VB.CommandButton CmdDesign 
         Height          =   345
         Index           =   0
         Left            =   9800
         Picture         =   "FrmContDlpa.frx":0F9E
         Style           =   1  'Graphical
         TabIndex        =   40
         ToolTipText     =   "Design"
         Top             =   5940
         Width           =   315
      End
      Begin VB.CommandButton CmdDesign 
         Height          =   345
         Index           =   1
         Left            =   10115
         Picture         =   "FrmContDlpa.frx":1490
         Style           =   1  'Graphical
         TabIndex        =   41
         ToolTipText     =   "Refresh"
         Top             =   5940
         Width           =   315
      End
      Begin VB.Frame FraLinCol 
         Height          =   1695
         Left            =   270
         TabIndex        =   2
         Top             =   960
         Width           =   11055
         Begin VB.CommandButton CmdOk 
            Enabled         =   0   'False
            Height          =   345
            Index           =   3
            Left            =   9570
            Picture         =   "FrmContDlpa.frx":1946
            Style           =   1  'Graphical
            TabIndex        =   10
            ToolTipText     =   "Incluir"
            Top             =   1020
            Width           =   915
         End
         Begin VB.TextBox TxtNumeroConta 
            Alignment       =   2  'Center
            Height          =   330
            Left            =   990
            MaxLength       =   7
            TabIndex        =   8
            Top             =   1020
            Visible         =   0   'False
            Width           =   840
         End
         Begin VB.CommandButton CmdOk 
            Enabled         =   0   'False
            Height          =   345
            Index           =   2
            Left            =   10170
            Picture         =   "FrmContDlpa.frx":1C88
            Style           =   1  'Graphical
            TabIndex        =   35
            ToolTipText     =   "Remover"
            Top             =   660
            Width           =   315
         End
         Begin VB.CommandButton CmdOk 
            Enabled         =   0   'False
            Height          =   345
            Index           =   1
            Left            =   9855
            Picture         =   "FrmContDlpa.frx":22B2
            Style           =   1  'Graphical
            TabIndex        =   12
            ToolTipText     =   "Intercalar"
            Top             =   660
            Width           =   315
         End
         Begin VB.TextBox TxtNumero 
            Alignment       =   2  'Center
            Height          =   345
            Left            =   990
            TabIndex        =   4
            Top             =   660
            Width           =   705
         End
         Begin VB.TextBox TxtDescricao 
            Height          =   345
            Left            =   2700
            MaxLength       =   50
            TabIndex        =   6
            Top             =   660
            Width           =   6645
         End
         Begin VB.CommandButton CmdOk 
            Enabled         =   0   'False
            Height          =   345
            Index           =   0
            Left            =   9550
            Picture         =   "FrmContDlpa.frx":2898
            Style           =   1  'Graphical
            TabIndex        =   11
            ToolTipText     =   "Incluir"
            Top             =   660
            Width           =   315
         End
         Begin VB.Label LblLinCol 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   240
            Left            =   10000
            TabIndex        =   44
            Top             =   270
            Width           =   75
         End
         Begin VB.Label LblNumeroDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            ForeColor       =   &H80000008&
            Height          =   345
            Left            =   1890
            TabIndex        =   9
            Top             =   1020
            Visible         =   0   'False
            Width           =   7455
         End
         Begin VB.Label LblNumeroConta 
            AutoSize        =   -1  'True
            Caption         =   "Conta :"
            Height          =   225
            Left            =   270
            TabIndex        =   7
            Top             =   1080
            Visible         =   0   'False
            Width           =   450
         End
         Begin VB.Label LblNumero 
            AutoSize        =   -1  'True
            Caption         =   "Numero :"
            Height          =   225
            Left            =   300
            TabIndex        =   3
            Top             =   660
            Width           =   585
         End
         Begin VB.Label LblDescricao 
            AutoSize        =   -1  'True
            Caption         =   "Descrição  : "
            Height          =   225
            Left            =   1830
            TabIndex        =   5
            Top             =   660
            Width           =   795
         End
      End
      Begin VB.Frame FraContas 
         Height          =   1695
         Left            =   150
         TabIndex        =   13
         Top             =   4150
         Width           =   11055
         Begin VB.CommandButton CmdTotal 
            Height          =   345
            Left            =   3900
            Picture         =   "FrmContDlpa.frx":3162
            Style           =   1  'Graphical
            TabIndex        =   22
            ToolTipText     =   "Totalizar Linha ou Coluna e Incluir"
            Top             =   1260
            Width           =   315
         End
         Begin VB.TextBox TxtColuna 
            Alignment       =   2  'Center
            Height          =   330
            Left            =   1680
            MaxLength       =   2
            TabIndex        =   17
            Top             =   240
            Width           =   400
         End
         Begin VB.TextBox TxtLinha 
            Alignment       =   2  'Center
            Height          =   330
            Left            =   520
            MaxLength       =   3
            TabIndex        =   15
            Top             =   240
            Width           =   540
         End
         Begin VB.Frame Frame3 
            Height          =   405
            Left            =   1020
            TabIndex        =   30
            Top             =   1230
            Width           =   2500
            Begin VB.OptionButton OptPer 
               Caption         =   "Mensal"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   225
               Index           =   2
               Left            =   1710
               TabIndex        =   33
               Top             =   120
               Width           =   750
            End
            Begin VB.OptionButton OptPer 
               Caption         =   "Trimestral"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   225
               Index           =   1
               Left            =   780
               TabIndex        =   32
               Top             =   120
               Width           =   950
            End
            Begin VB.OptionButton OptPer 
               Caption         =   "Anual"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   225
               Index           =   0
               Left            =   60
               TabIndex        =   31
               Top             =   120
               Width           =   950
            End
         End
         Begin VB.Frame Frame1 
            Height          =   375
            Left            =   1020
            TabIndex        =   25
            Top             =   840
            Width           =   3225
            Begin VB.OptionButton OptVlr 
               Caption         =   "Final"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   225
               Index           =   3
               Left            =   2500
               TabIndex        =   29
               Top             =   120
               Value           =   -1  'True
               Width           =   800
            End
            Begin VB.OptionButton OptVlr 
               Caption         =   "Crédito"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   225
               Index           =   2
               Left            =   1700
               TabIndex        =   28
               Top             =   120
               Width           =   800
            End
            Begin VB.OptionButton OptVlr 
               Caption         =   "Débito"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   225
               Index           =   1
               Left            =   920
               TabIndex        =   27
               Top             =   120
               Width           =   800
            End
            Begin VB.OptionButton OptVlr 
               Caption         =   "Anterior"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   6.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   225
               Index           =   0
               Left            =   120
               TabIndex        =   26
               Top             =   120
               Width           =   800
            End
         End
         Begin VB.CommandButton CmIncluir 
            Height          =   345
            Left            =   3600
            Picture         =   "FrmContDlpa.frx":3A2C
            Style           =   1  'Graphical
            TabIndex        =   21
            ToolTipText     =   "Incluir"
            Top             =   1260
            Width           =   315
         End
         Begin VB.OptionButton OptSoma 
            Caption         =   "-"
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   15.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Index           =   1
            Left            =   60
            TabIndex        =   24
            Top             =   1290
            Width           =   1000
         End
         Begin VB.OptionButton OptSoma 
            Caption         =   "+"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   15.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   360
            Index           =   0
            Left            =   60
            TabIndex        =   23
            Top             =   1020
            Value           =   -1  'True
            Width           =   1000
         End
         Begin VB.ListBox Lista 
            Height          =   1320
            Left            =   4320
            Sorted          =   -1  'True
            TabIndex        =   34
            ToolTipText     =   "Duplo Click para Excluir"
            Top             =   180
            Width           =   6585
         End
         Begin VB.TextBox TxtConta 
            Alignment       =   2  'Center
            Height          =   330
            Left            =   3390
            MaxLength       =   7
            TabIndex        =   19
            Top             =   240
            Width           =   840
         End
         Begin VB.Label LblColuna 
            AutoSize        =   -1  'True
            Caption         =   "Coluna :"
            Height          =   225
            Left            =   1100
            TabIndex        =   16
            Top             =   240
            Width           =   525
         End
         Begin VB.Label LblLinha 
            AutoSize        =   -1  'True
            Caption         =   "Linha :"
            Height          =   225
            Left            =   30
            TabIndex        =   14
            Top             =   240
            Width           =   420
         End
         Begin VB.Label LblConta 
            AutoSize        =   -1  'True
            Caption         =   "Conta :"
            Height          =   225
            Left            =   2800
            TabIndex        =   18
            Top             =   270
            Width           =   450
         End
         Begin VB.Label LblContaDescricao 
            BackColor       =   &H80000005&
            BorderStyle     =   1  'Fixed Single
            ForeColor       =   &H80000008&
            Height          =   315
            Left            =   60
            TabIndex        =   20
            Top             =   570
            Width           =   4200
         End
      End
      Begin MSComctlLib.ListView ListaView 
         Height          =   3915
         Left            =   90
         TabIndex        =   1
         Top             =   330
         Width           =   11200
         _ExtentX        =   19764
         _ExtentY        =   6906
         Sorted          =   -1  'True
         LabelWrap       =   -1  'True
         HideSelection   =   -1  'True
         FullRowSelect   =   -1  'True
         GridLines       =   -1  'True
         _Version        =   393217
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BorderStyle     =   1
         Appearance      =   1
         NumItems        =   0
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   9720
         Top             =   5940
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         WindowControlBox=   -1  'True
         WindowMaxButton =   -1  'True
         WindowMinButton =   -1  'True
         WindowState     =   2
         PrintFileLinesPerPage=   60
         WindowShowGroupTree=   -1  'True
         WindowShowSearchBtn=   -1  'True
         WindowShowPrintSetupBtn=   -1  'True
      End
   End
End
Attribute VB_Name = "FrmContDlpa"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    FraLinCol.Top = 4250
    FraLinCol.Left = 120
    FraContas.Visible = True
    FraContas.Top = 4250
    FraContas.Left = 120
    FraContas.Visible = False
    TxtLinha = ""
    TxtColuna = ""
    ListaView.LabelEdit = lvwManual
    Me.Show
    AjustaTotal
    DispDesign
    TxtNumero.SetFocus
End Sub
Private Sub ListaView_Click()
   If OptSel(0).Value = True Then
        TxtNumero = Left(ListaView.SelectedItem.ListSubItems.Item(1).Text, 3)
        SQL = " SELECT Descricao FROM ContDlpaLin WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + " AND  Linha = " + MSqlStr(TxtNumero)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
           TxtDescricao = MNull(TblCons("Descricao"))
        End If
        Set TblCons = Nothing
   End If
    If OptSel(2).Value = True Then
        TxtLinha = Left(ListaView.SelectedItem.ListSubItems.Item(1).Text, 3)
        DispConta
    End If
End Sub
Private Sub ListaView_ColumnClick(ByVal ColumnHeader As MSComctlLib.ColumnHeader)
    If OptSel(1).Value = True Then
        TxtNumero = Left(ColumnHeader, 2)
        SQL = " SELECT * FROM ContDlpaCol WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + " AND  Coluna = " + MSqlStr(TxtNumero)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
           TxtDescricao = MNull(TblCons("Descricao"))
           TxtNumeroConta = MNull(TblCons("Conta"))
           DescricaoNumeroConta
        End If
        Set TblCons = Nothing
    End If
    If OptSel(2).Value = True Then
        TxtLinha = Left(ListaView.SelectedItem.ListSubItems.Item(1).Text, 3)
        TxtColuna = Left(ColumnHeader, 2)
        DispConta
    End If
End Sub
Private Sub OptSel_Click(Index As Integer)
    TxtNumero = ""
    TxtDescricao = ""
    If Index = 0 Or Index = 1 Then
       FraLinCol.Visible = True
       FraContas.Visible = False
       TxtNumero.SetFocus
       If Index = 0 Then
            LblNumeroConta.Visible = False
            TxtNumeroConta.Visible = False
            LblNumeroDescricao.Visible = False
            CmdOk(3).Visible = False
       Else
            LblNumeroConta.Visible = True
            TxtNumeroConta.Visible = True
            LblNumeroDescricao.Visible = True
            CmdOk(3).Visible = True
       End If
    Else
        FraLinCol.Visible = False
        FraContas.Visible = True
        TxtLinha.SetFocus
        '***************************************************************************************************
        SQL = " SELECT *" + Chr(13)
        SQL = SQL + " FROM   (" + Chr(13)
        SQL = SQL + "         SELECT ATM" + Chr(13)
        SQL = SQL + "         FROM   ContDlpaCta" + Chr(13)
        SQL = SQL + "         WHERE SUBSTR (MesAno,3,2) = " + MSqlStr(Format(TblWorkEmp("Data"), "YY")) + Chr(13)
        SQL = SQL + "         ORDER BY SUBSTR (MesAno,3,2) ,SUBSTR (MesAno,1,2)" + Chr(13)
        SQL = SQL + "        )" + Chr(13)
        SQL = SQL + " WHERE ROWNUM = 1" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            If TblCons("ATM") = "A" Then OptPer(0).Value = True
            If TblCons("ATM") = "T" Then OptPer(1).Value = True
            If TblCons("ATM") = "M" Then OptPer(2).Value = True
        End If
        Set TblCons = Nothing
        '***************************************************************************************************
    End If
End Sub
Private Sub CmdDesign_Click(Index As Integer)
    If Index = 0 Then
       FraOpcao.Visible = True
       OptSel(0).Value = True
       FraLinCol.Visible = True
       DispDesign
       TxtNumero.SetFocus
    End If
    If Index = 1 Or Index = 2 Then
       FraOpcao.Visible = False
       FraLinCol.Visible = False
       FraContas.Visible = False
       DispRefresh
       If Index = 2 Then ImpVideo
    End If
    If Index = 3 Then Unload Me
End Sub
Private Sub TxtNumero_Change()
    If MVal(TxtNumero) <> 0 Then
        If OptSel(0).Value = True Then
           TxtNumero = Left(TxtNumero, 3)
           LblLinCol = "LINHA " + TxtNumero
        Else
           TxtNumero = Left(TxtNumero, 2)
           LblLinCol = "COLUNA " + TxtNumero
        End If
    Else
        LblLinCol = ""
    End If
    If (OptSel(0).Value = True And Len(TxtNumero) = 3) Or (OptSel(1).Value = True And Len(TxtNumero) = 2) Then
       CmdOk(0).Enabled = True
       CmdOk(1).Enabled = True
       CmdOk(2).Enabled = True
       CmdOk(3).Enabled = True
       TxtNumeroConta.Enabled = True
    Else
       CmdOk(0).Enabled = False
       CmdOk(1).Enabled = False
       CmdOk(2).Enabled = False
       CmdOk(3).Enabled = False
       TxtNumeroConta.Enabled = False
    End If
End Sub
Private Sub TxtNumero_GotFocus()
    TxtNumero.SelStart = 0
    TxtNumero.SelLength = Len(TxtNumero)
    TxtNumero.BackColor = &H80000016
End Sub
Private Sub TxtNumero_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNumero_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNumero_LostFocus()
    TxtNumero.BackColor = &H80000005
    MensStatusBar ""
    If Len(TxtNumero) <> 0 Then
        If OptSel(0).Value = True Then
            MascTip = "###": MascCpo = TxtNumero: Mascara: TxtNumero = MascRet
            SQL = " SELECT Descricao FROM ContDlpaLin WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + " AND  Linha = " + MSqlStr(TxtNumero)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
               TxtDescricao = MNull(TblCons("Descricao"))
            End If
            Set TblCons = Nothing
        Else
            MascTip = "##": MascCpo = TxtNumero: Mascara: TxtNumero = MascRet
            If TxtNumero > "01" Then
               MsgBox "Somente poderá ter uma Coluna", vbExclamation, "Atenção"
               TxtNumero = "01"
               TxtNumero.SetFocus
               Exit Sub
            End If
            SQL = " SELECT * FROM ContDlpaCol WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + " + " And Coluna = " + MSqlStr(TxtNumero)"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
               TxtDescricao = MNull(TblCons("Descricao"))
               TxtNumeroConta = MNull(TblCons("Conta"))
               DescricaoNumeroConta
            End If
            Set TblCons = Nothing
        End If
    End If
    AjustaTotal
End Sub
Private Sub TxtDescricao_GotFocus()
    If TxtNumero = "" Then
       TxtNumero.SetFocus
       Exit Sub
    End If
    TxtDescricao.SelStart = 0
    TxtDescricao.SelLength = Len(TxtDescricao)
    TxtDescricao.BackColor = &H80000016
End Sub
Private Sub TxtDescricao_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDescricao_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii = Asc("'") Then KeyAscii = Asc("´"): Exit Sub
End Sub
Private Sub TxtDescricao_LostFocus()
    TxtDescricao.BackColor = &H80000005
    MensStatusBar ""
End Sub
Private Sub CmdOk_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then KeyAscii = 0: CmdOk_Click (Index)
End Sub
Private Sub CmdOk_Click(Index As Integer)
    If OptSel(0).Value = True Then Tabela = "ContDlpaLin": Cpo = "Linha"
    If OptSel(1).Value = True Then Tabela = "ContDlpaCol": Cpo = "Coluna"
    If Index = 0 Then
        SQL = " SELECT " + Cpo + " FROM " + Tabela + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + " AND  " + Cpo + " = " + MSqlStr(TxtNumero)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
           SQL = " UPDATE " + Tabela + " SET" + Chr(13)
           If Cpo = "Coluna" Then
              SQL = SQL + " Conta = " + MSqlStr(TxtNumeroConta) + "," + Chr(13)
           End If
           SQL = SQL + " Descricao = " + MSqlStr(TxtDescricao) + Chr(13)
           SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
           SQL = SQL + " AND   " + Cpo + " = " + MSqlStr(TxtNumero)
           AbreTabela.SqlSELECT (SQL)
        Else
           SQL = " INSERT INTO  " + Tabela + " (" + Chr(13)
           SQL = SQL + " Empresa   ," + Chr(13)
           SQL = SQL + " MesAno    ," + Chr(13)
           SQL = SQL + " " + Cpo + "     ," + Chr(13)
           If Cpo = "Coluna" Then
              SQL = SQL + " Conta ," + Chr(13)
           End If
           SQL = SQL + " Descricao )" + Chr(13)
           SQL = SQL + " VALUES (" + Chr(13)
           SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
           SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + "," + Chr(13)
           SQL = SQL + MSqlStr(TxtNumero) + "," + Chr(13)
           If Cpo = "Coluna" Then
              SQL = SQL + MSqlStr(TxtNumeroConta) + "," + Chr(13)
           End If
           SQL = SQL + MSqlStr(TxtDescricao) + ")"
           AbreTabela.SqlSELECT (SQL)
        End If
        Set TblCons = Nothing
    End If
    If Index = 1 Then
            If OptSel(0).Value = True Then
                If TxtNumero = "999" Then Exit Sub
                '********************************************************************************************************************
                SQL = " SELECT * FROM ContDlpaLin " + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                SQL = SQL + " ORDER BY Linha DESC"
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then
                   TblCons.MoveFirst
                   AC = 0
                   While Not (TblCons.EOF Or TblCons("Linha") < TxtNumero)
                        If AC = 0 Then
                            SQL = " INSERT INTO ContDlpaLin (" + Chr(13)
                            SQL = SQL + " Empresa   ," + Chr(13)
                            SQL = SQL + " MesAno    ," + Chr(13)
                            SQL = SQL + " Linha     ," + Chr(13)
                            SQL = SQL + " Descricao )" + Chr(13)
                            SQL = SQL + " VALUES (" + Chr(13)
                            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
                            SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + "," + Chr(13)
                            SQL = SQL + MSqlStr(PFormat(TblCons("Linha") + 1, "###")) + "," + Chr(13)
                            SQL = SQL + MSqlStr(TblCons("Descricao")) + ")"
                            AbreTabela.SqlSELECT (SQL)
                            '*********************************************************************************************************
                            AC = 1
                            '*********************************************************************************************************
                         Else
                            SQL = " UPDATE ContDlpaLin SET" + Chr(13)
                            SQL = SQL + " Descricao = " + MSqlStr(TblCons("Descricao")) + Chr(13)
                            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                            SQL = SQL + " AND   Linha = " + MSqlStr(PFormat(TblCons("Linha") + 1, "###")) + Chr(13)
                            AbreTabela.SqlSELECT (SQL)
                         End If
                         '***********************************************************************************************************
                         SQL = " UPDATE ContDlpaCta SET" + Chr(13)
                         SQL = SQL + " Linha = " + MSqlStr(PFormat(TblCons("Linha") + 1, "###")) + Chr(13)
                         SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                         SQL = SQL + " AND   Linha = " + MSqlStr(TblCons("Linha"))
                         AbreTabela.SqlSELECT (SQL)
                         '***********************************************************************************************************
                      TblCons.MoveNext
                   Wend
                End If
                '********************************************************************************************************************
                Set TblCons = Nothing
                '********************************************************************************************************************
                SQL = " UPDATE ContDlpaLin SET" + Chr(13)
                SQL = SQL + " Descricao = " + MSqlStr(TxtDescricao) + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                SQL = SQL + " AND   Linha = " + MSqlStr(TxtNumero)
                AbreTabela.SqlSELECT (SQL)
                '********************************************************************************************************************
                SQL = " UPDATE ContDlpaCta SET" + Chr(13)
                SQL = SQL + " Linha = " + MSqlStr(PFormat(TxtNumero + 1, "###")) + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                SQL = SQL + " AND   Linha = " + MSqlStr(TxtNumero)
                AbreTabela.SqlSELECT (SQL)
                '********************************************************************************************************************
            End If
            If OptSel(1).Value = True Then
                If TxtNumero = "99" Then Exit Sub
                '********************************************************************************************************************
                SQL = " SELECT * FROM ContDlpaCol " + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                SQL = SQL + " ORDER BY Coluna DESC"
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then
                   TblCons.MoveFirst
                   AC = 0
                   While Not (TblCons.EOF Or TblCons("Coluna") < TxtNumero)
                        If AC = 0 Then
                            SQL = " INSERT INTO ContDlpaCol (" + Chr(13)
                            SQL = SQL + " Empresa   ," + Chr(13)
                            SQL = SQL + " MesAno    ," + Chr(13)
                            SQL = SQL + " Coluna    ," + Chr(13)
                            SQL = SQL + " Conta     ," + Chr(13)
                            SQL = SQL + " Descricao )" + Chr(13)
                            SQL = SQL + " VALUES (" + Chr(13)
                            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
                            SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + "," + Chr(13)
                            SQL = SQL + MSqlStr(PFormat(TblCons("Coluna") + 1, "##")) + "," + Chr(13)
                            SQL = SQL + MSqlStr(TblCons("Conta")) + "," + Chr(13)
                            SQL = SQL + MSqlStr(TblCons("Descricao")) + ")"
                            AbreTabela.SqlSELECT (SQL)
                            '*********************************************************************************************************
                            AC = 1
                            '*********************************************************************************************************
                         Else
                            SQL = " UPDATE ContDlpaCol SET" + Chr(13)
                            SQL = SQL + " Descricao = " + MSqlStr(TblCons("Descricao")) + Chr(13)
                            SQL = SQL + " Conta = " + MSqlStr(TblCons("Conta")) + "," + Chr(13)
                            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                            SQL = SQL + " AND   Coluna = " + MSqlStr(PFormat(TblCons("Coluna") + 1, "##")) + Chr(13)
                            AbreTabela.SqlSELECT (SQL)
                         End If
                         '***********************************************************************************************************
                         SQL = " UPDATE ContDlpaCta SET" + Chr(13)
                         SQL = SQL + " Coluna = " + MSqlStr(PFormat(TblCons("Coluna") + 1, "##")) + Chr(13)
                         SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                         SQL = SQL + " AND   Coluna = " + MSqlStr(TblCons("Coluna"))
                         AbreTabela.SqlSELECT (SQL)
                         '***********************************************************************************************************
                      TblCons.MoveNext
                   Wend
                End If
                '********************************************************************************************************************
                Set TblCons = Nothing
                '********************************************************************************************************************
                SQL = " UPDATE ContDlpaCol SET" + Chr(13)
                SQL = SQL + " Descricao = " + MSqlStr(TxtDescricao) + "," + Chr(13)
                SQL = SQL + " Conta = " + MSqlStr(TxtNumeroConta) + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                SQL = SQL + " AND   Coluna = " + MSqlStr(TxtNumero)
                AbreTabela.SqlSELECT (SQL)
                '********************************************************************************************************************
                SQL = " UPDATE ContDlpaCta SET" + Chr(13)
                SQL = SQL + " Coluna = " + MSqlStr(PFormat(TxtNumero + 1, "##")) + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                SQL = SQL + " AND   Coluna = " + MSqlStr(TxtNumero)
                AbreTabela.SqlSELECT (SQL)
                '********************************************************************************************************************
            End If
    End If
    If Index = 2 Then
            If OptSel(0).Value = True Then
                '********************************************************************************************************************
                SQL = " SELECT * FROM ContDlpaLin " + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                SQL = SQL + " AND   Linha >= " + MSqlStr(TxtNumero) + Chr(13)
                SQL = SQL + " ORDER BY Linha"
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then
                    TblCons.MoveFirst
                    '****************************************************************************************************************
                    AC = ""
                    '****************************************************************************************************************
                    While Not (TblCons.EOF)
                        If AC = "" Then
                            SQL = " DELETE ContDlpaCta" + Chr(13)
                            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                            SQL = SQL + " AND   Linha = " + MSqlStr(TblCons("Linha")) + Chr(13)
                            AbreTabela.SqlSELECT (SQL)
                            '********************************************************************************************************
                            SQL = " DELETE ContDlpaLin" + Chr(13)
                            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                            SQL = SQL + " AND   Linha = " + MSqlStr(TblCons("Linha")) + Chr(13)
                            AbreTabela.SqlSELECT (SQL)
                        Else
                            SQL = " INSERT INTO ContDlpaLin (" + Chr(13)
                            SQL = SQL + " MesAno    ," + Chr(13)
                            SQL = SQL + " Empresa   ," + Chr(13)
                            SQL = SQL + " Linha     ," + Chr(13)
                            SQL = SQL + " Descricao )" + Chr(13)
                            SQL = SQL + " VALUES (" + Chr(13)
                            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
                            SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + "," + Chr(13)
                            SQL = SQL + MSqlStr(AC) + "," + Chr(13)
                            SQL = SQL + MSqlStr(TblCons("Descricao")) + ")"
                            AbreTabela.SqlSELECT (SQL)
                            '********************************************************************************************************
                            SQL = " UPDATE ContDlpaCta SET" + Chr(13)
                            SQL = SQL + " Linha = " + MSqlStr(AC) + Chr(13)
                            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                            SQL = SQL + " AND   Linha = " + MSqlStr(TblCons("Linha"))
                            AbreTabela.SqlSELECT (SQL)
                            '********************************************************************************************************
                            SQL = " DELETE ContDlpaLin" + Chr(13)
                            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                            SQL = SQL + " AND   Linha = " + MSqlStr(TblCons("Linha")) + Chr(13)
                            AbreTabela.SqlSELECT (SQL)
                            '********************************************************************************************************
                        End If
                        '************************************************************************************************************
                        AC = TblCons("Linha")
                        '************************************************************************************************************
                        TblCons.MoveNext
                   Wend
                '********************************************************************************************************************
                End If
                '********************************************************************************************************************
                Set TblCons = Nothing
            End If
            If OptSel(1).Value = True Then
                '********************************************************************************************************************
                SQL = " SELECT * FROM ContDlpaCol " + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                SQL = SQL + " AND   Coluna >= " + MSqlStr(TxtNumero) + Chr(13)
                SQL = SQL + " ORDER BY Coluna"
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If Not (TblCons.EOF) Then
                    TblCons.MoveFirst
                    '****************************************************************************************************************
                    AC = ""
                    '****************************************************************************************************************
                    While Not (TblCons.EOF)
                        If AC = "" Then
                            SQL = " DELETE ContDlpaCta" + Chr(13)
                            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                            SQL = SQL + " AND   Coluna = " + MSqlStr(TblCons("Coluna")) + Chr(13)
                            AbreTabela.SqlSELECT (SQL)
                            '********************************************************************************************************
                            SQL = " DELETE ContDlpaCol" + Chr(13)
                            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                            SQL = SQL + " AND   Coluna = " + MSqlStr(TblCons("Coluna")) + Chr(13)
                            AbreTabela.SqlSELECT (SQL)
                        Else
                            SQL = " INSERT INTO ContDlpaCol (" + Chr(13)
                            SQL = SQL + " Empresa   ," + Chr(13)
                            SQL = SQL + " MesAno    ," + Chr(13)
                            SQL = SQL + " Coluna     ," + Chr(13)
                            SQL = SQL + " Descricao )" + Chr(13)
                            SQL = SQL + " VALUES (" + Chr(13)
                            SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
                            SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + "," + Chr(13)
                            SQL = SQL + MSqlStr(AC) + "," + Chr(13)
                            SQL = SQL + MSqlStr(TblCons("Descricao")) + ")"
                            AbreTabela.SqlSELECT (SQL)
                            '********************************************************************************************************
                            SQL = " UPDATE ContDlpaCta SET" + Chr(13)
                            SQL = SQL + " Coluna = " + MSqlStr(AC) + Chr(13)
                            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                            SQL = SQL + " AND   Coluna = " + MSqlStr(TblCons("Coluna"))
                            AbreTabela.SqlSELECT (SQL)
                            '********************************************************************************************************
                            SQL = " DELETE ContDlpaCol" + Chr(13)
                            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                            SQL = SQL + " AND   Coluna = " + MSqlStr(TblCons("Coluna")) + Chr(13)
                            AbreTabela.SqlSELECT (SQL)
                            '********************************************************************************************************
                        End If
                        '************************************************************************************************************
                        AC = TblCons("Coluna")
                        '************************************************************************************************************
                        TblCons.MoveNext
                   Wend
                End If
                '********************************************************************************************************************
                Set TblCons = Nothing
                '********************************************************************************************************************
            End If
    End If
    If Index = 3 Then
        TxtDescricao = Trim(Mid(LblNumeroDescricao, InStr(LblNumeroDescricao, " ") + 1))
        CmdOk(0).SetFocus
        Exit Sub
    End If
    '********************************************************************************************************************************
    AjustaTotal
    '********************************************************************************************************************************
    TxtNumero = ""
    TxtDescricao = ""
    TxtNumeroConta = ""
    LblNumeroDescricao = ""
    DispDesign
    TxtNumero.SetFocus
End Sub
Private Sub TxtLinha_GotFocus()
    TxtLinha.SelStart = 0
    TxtLinha.SelLength = Len(TxtLinha)
    TxtLinha.BackColor = &H80000016
End Sub
Private Sub TxtLinha_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLinha_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtLinha_LostFocus()
    TxtLinha.BackColor = &H80000005
    MensStatusBar ""
    If TxtLinha = "" Then Exit Sub
    MascTip = "###": MascCpo = TxtLinha: Mascara: TxtLinha = MascRet
    SQL = " SELECT Linha FROM ContDlpaLin WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + " AND  Linha = " + MSqlStr(TxtLinha)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        MsgBox "Linha Não Cadastrada", vbExclamation, "Atenção"
        TxtLinha = ""
        TxtLinha.SetFocus
    End If
    Set TblCons = Nothing
    DispConta
    If TxtLinha = "001" Then
       OptVlr(0).Value = True
    End If
End Sub
Private Sub TxtColuna_GotFocus()
    TxtColuna.SelStart = 0
    TxtColuna.SelLength = Len(TxtColuna)
    TxtColuna.BackColor = &H80000016
End Sub
Private Sub TxtColuna_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtColuna_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtColuna_LostFocus()
    TxtColuna.BackColor = &H80000005
    MensStatusBar ""
    If TxtColuna = "" Then Exit Sub
    MascTip = "##": MascCpo = TxtColuna: Mascara: TxtColuna = MascRet
    SQL = " SELECT Coluna FROM ContDlpaCol WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + " AND  Coluna = " + MSqlStr(TxtColuna)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
        MsgBox "Coluna Não Cadastrada", vbExclamation, "Atenção"
        TxtColuna = ""
        TxtColuna.SetFocus
    End If
    Set TblCons = Nothing
    DispConta
End Sub
Private Sub TxtConta_GotFocus()
    If TxtLinha = "" Then
       TxtLinha.SetFocus
       Exit Sub
    End If
    If TxtColuna = "" Then
       TxtColuna.SetFocus
       Exit Sub
    End If
    MensStatusBar "[F1]-Grid"
    TxtConta.SelStart = 0
    TxtConta.SelLength = Len(TxtConta)
    TxtConta.BackColor = &H80000016
End Sub
Private Sub TxtConta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtConta = ""
        FocoPoint = True
        Set Foco = Me.TxtConta
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtConta_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtConta_LostFocus()
    TxtConta.BackColor = &H80000005
    If TxtConta = "" Then Exit Sub
    MensStatusBar ""
    If Len(TxtConta) <> 0 Then
        MascTip = "#####-#": MascCpo = TxtConta: Mascara: TxtConta = MascRet
        DescricaoConta
    End If
End Sub
Private Sub DescricaoConta()
    If TxtConta = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Redutor = " + MSqlStr(TxtConta)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblContaDescricao.Caption = MNull(TblCons("Classificacao")) + "  " + MNull(TblCons("Descricao"))
    Else
        LblContaDescricao.Caption = ""
        If TxtConta <> "" Then
            MsgBox "Conta Não Cadastrado", vbExclamation, "Atenção"
            TxtConta.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub TxtNumeroConta_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtNumeroConta.SelStart = 0
    TxtNumeroConta.SelLength = Len(TxtNumeroConta)
    TxtNumeroConta.BackColor = &H80000016
End Sub
Private Sub TxtNumeroConta_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtNumeroConta = ""
        FocoPoint = True
        Set Foco = Me.TxtNumeroConta
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtNumeroConta_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtNumeroConta_LostFocus()
    TxtNumeroConta.BackColor = &H80000005
    If TxtNumeroConta = "" Then Exit Sub
    MensStatusBar ""
    If Len(TxtNumeroConta) <> 0 Then
        MascTip = "#####-#": MascCpo = TxtNumeroConta: Mascara: TxtNumeroConta = MascRet
        DescricaoNumeroConta
    End If
End Sub
Private Sub DescricaoNumeroConta()
    LblNumeroDescricao.Caption = ""
    If TxtNumeroConta = "" Then Exit Sub
    SQL = "SELECT * FROM ContPlano WHERE Redutor = " + MSqlStr(TxtNumeroConta)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        LblNumeroDescricao.Caption = MNull(TblCons("Classificacao")) + "  " + MNull(TblCons("Descricao"))
        
        SQL = " SELECT COUNT(*)" + Chr(13)
        SQL = SQL + " FROM (" + Chr(13)
        SQL = SQL + "       SELECT DISTINCT Linha FROM ContDlpaCta" + Chr(13)
        SQL = SQL + "       WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
        SQL = SQL + "       AND   Coluna = " + MSqlStr(TxtNumero) + Chr(13)
        SQL = SQL + "       AND   Linha <> '001'" + Chr(13)
        SQL = SQL + "       AND   Linha <> (SELECT MAX(Linha) FROM ContDlpalin" + Chr(13)
        SQL = SQL + "                       WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
        SQL = SQL + "                     )" + Chr(13)
        SQL = SQL + "      )" + Chr(13)
        Set TblConsTeste = AbreTabela.SqlSELECT(SQL)
        If TblConsTeste(0) > 1 And TblCons("Elementar") = "E" Then
            MsgBox "Tem que ser Conta Sintética", vbExclamation, "Atenção"
        End If
        Set TblConsTeste = Nothing
        
    Else
        LblNumeroDescricao.Caption = ""
        If TxtNumeroConta <> "" Then
            MsgBox "Conta Não Cadastrado", vbExclamation, "Atenção"
            TxtNumeroConta.SetFocus
        End If
    End If
    Set TblCons = Nothing
End Sub
Private Sub OptVlr_Click(Index As Integer)
    If TxtLinha = "001" And Index <> 0 Then
       MsgBox "Para a Linha 001-Saldo Inicial" + Chr(13) + "Opte pela situação Anterior", vbInformation, "Atenção"
    End If
End Sub
Private Sub CmdTotal_Click()
100
    LinCol = UCase(InputBox("TOTAL DAS LINHAS OU COLUNAS  (L ou  C)", "ATENÇÃO ! ! !", "", MDIForm1.Width / 2 - 2900, MDIForm1.Height / 2 - 900))
    If Trim(LinCol) = "" Then Exit Sub
    If MIf(LinCol, "L,C") = False Then GoTo 100
    '********************************************************************************************************************
    SQL = " DELETE ContDlpaCta " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Linha = " + MSqlStr(TxtLinha) + Chr(13)
    SQL = SQL + " AND   Coluna = " + MSqlStr(TxtColuna) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    If LinCol = "L" Then
       Sequencia = 0
       For Lin = 1 To MVal(TxtLinha) - 1
            SQL = " SELECT Empresa,Linha,Coluna,Sequencia,PosNeg,Conta,ADCF,ATM" + Chr(13)
            SQL = SQL + " FROM ContDlpaCta" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
            SQL = SQL + " AND   Linha = " + MSqlStr(PFormat(Lin, "###")) + Chr(13)
            SQL = SQL + " AND   Coluna = " + MSqlStr(TxtColuna) + Chr(13)
            SQL = SQL + " ORDER BY Sequencia"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                        Sequencia = PFormat(MVal(Sequencia) + 1, "#####")
                        '************************************************************************************************
                        SQL = " INSERT INTO ContDlpaCta (Empresa,MesAno,Linha,Coluna,Sequencia,PosNeg,Conta,ADCF,ATM)"
                        SQL = SQL + " VALUES (" + Chr(13)
                        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
                        SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + "," + Chr(13)
                        SQL = SQL + MSqlStr(TxtLinha) + "," + Chr(13)
                        SQL = SQL + MSqlStr(TxtColuna) + "," + Chr(13)
                        SQL = SQL + MSqlStr(Sequencia) + "," + Chr(13)
                        SQL = SQL + MSqlStr(TblCons("PosNeg")) + "," + Chr(13)
                        SQL = SQL + MSqlStr(TblCons("Conta")) + "," + Chr(13)
                        SQL = SQL + MSqlStr(TblCons("ADCF")) + "," + Chr(13)
                        SQL = SQL + MSqlStr(TblCons("ATM")) + ")"
                        AbreTabela.SqlSELECT (SQL)
                        '************************************************************************************************
                        TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
       Next Lin
    Else
       Sequencia = 0
       For Col = 1 To MVal(TxtColuna) - 1
            SQL = " SELECT Empresa,Linha,Coluna,Sequencia,PosNeg,Conta,ADCF,ATM" + Chr(13)
            SQL = SQL + " FROM ContDlpaCta" + Chr(13)
            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
            SQL = SQL + " AND   Linha = " + MSqlStr(TxtLinha) + Chr(13)
            SQL = SQL + " AND   Coluna = " + MSqlStr(PFormat(Col, "##")) + Chr(13)
            SQL = SQL + " ORDER BY Sequencia"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
                TblCons.MoveFirst
                While Not (TblCons.EOF)
                        Sequencia = PFormat(MVal(Sequencia) + 1, "#####")
                        '************************************************************************************************
                        SQL = " INSERT INTO ContDlpaCta (Empresa,MesAno,Linha,Coluna,Sequencia,PosNeg,Conta,ADCF,ATM)"
                        SQL = SQL + " VALUES (" + Chr(13)
                        SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
                        SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + "," + Chr(13)
                        SQL = SQL + MSqlStr(TxtLinha) + "," + Chr(13)
                        SQL = SQL + MSqlStr(TxtColuna) + "," + Chr(13)
                        SQL = SQL + MSqlStr(Sequencia) + "," + Chr(13)
                        SQL = SQL + MSqlStr(TblCons("PosNeg")) + "," + Chr(13)
                        SQL = SQL + MSqlStr(TblCons("Conta")) + "," + Chr(13)
                        SQL = SQL + MSqlStr(TblCons("ADCF")) + "," + Chr(13)
                        SQL = SQL + MSqlStr(TblCons("ATM")) + ")"
                        AbreTabela.SqlSELECT (SQL)
                        '************************************************************************************************
                        TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
       Next Col
    End If
    '********************************************************************************************************************
    TxtConta = ""
    LblContaDescricao = ""
    '********************************************************************************************************************
    DispConta
    DispDesign
    '********************************************************************************************************************
End Sub
Private Sub CmIncluir_Click()
    If TxtLinha = "" Or TxtColuna = "" Or TxtConta = "" Then Exit Sub
    '********************************************************************************************************************
    SQL = " SELECT MAX(Sequencia)" + Chr(13)
    SQL = SQL + " FROM ContDlpaCta" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Linha = " + MSqlStr(TxtLinha) + Chr(13)
    SQL = SQL + " AND   Coluna = " + MSqlStr(TxtColuna) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Sequencia = PFormat(MVal(TblCons(0)) + 1, "#####")
    Set TblCons = Nothing
    '********************************************************************************************************************
    If OptSoma(0).Value = True Then PosNeg = "+" Else PosNeg = "-"
    If OptVlr(0).Value = True Then ADCF = "A"
    If OptVlr(1).Value = True Then ADCF = "D"
    If OptVlr(2).Value = True Then ADCF = "C"
    If OptVlr(3).Value = True Then ADCF = "F"
    If OptPer(0).Value = True Then ATM = "A"
    If OptPer(1).Value = True Then ATM = "T"
    If OptPer(2).Value = True Then ATM = "M"
    '********************************************************************************************************************
    SQL = " INSERT INTO ContDlpaCta (Empresa,MesAno,Linha,Coluna,Sequencia,PosNeg,Conta,ADCF,ATM)"
    SQL = SQL + " VALUES (" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
    SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + "," + Chr(13)
    SQL = SQL + MSqlStr(TxtLinha) + "," + Chr(13)
    SQL = SQL + MSqlStr(TxtColuna) + "," + Chr(13)
    SQL = SQL + MSqlStr(Sequencia) + "," + Chr(13)
    SQL = SQL + MSqlStr(PosNeg) + "," + Chr(13)
    SQL = SQL + MSqlStr(TxtConta) + "," + Chr(13)
    SQL = SQL + MSqlStr(ADCF) + "," + Chr(13)
    SQL = SQL + MSqlStr(ATM) + ")"
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    SQL = " SELECT Elementar" + Chr(13)
    SQL = SQL + " FROM ContPlano" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Redutor IN (SELECT Conta FROM ContDlpaCol" + Chr(13)
    SQL = SQL + "                   WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + "                   AND   Coluna = " + MSqlStr(TxtColuna) + Chr(13)
    SQL = SQL + "                  )" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    '********************************************************************************************************************
    If Not (TblCons.EOF) Then
        SQL = " SELECT COUNT(*)" + Chr(13)
        SQL = SQL + " FROM (" + Chr(13)
        SQL = SQL + "       SELECT DISTINCT Linha FROM ContDlpacta" + Chr(13)
        SQL = SQL + "       WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
        SQL = SQL + "       AND   Coluna = " + MSqlStr(TxtColuna) + Chr(13)
        SQL = SQL + "       AND   Linha <> '001'" + Chr(13)
        SQL = SQL + "       AND   Linha <> (SELECT MAX(Linha) FROM ContDlpalin" + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
        SQL = SQL + "                       WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                     )" + Chr(13)
        SQL = SQL + "      )" + Chr(13)
        Set TblConsTeste = AbreTabela.SqlSELECT(SQL)
        If TblConsTeste(0) > 1 And TblCons("Elementar") = "E" Then
            MsgBox "Mude a Conta do Saldo Final da Coluna " + TxtColuna + " para Sintética", vbExclamation, "Atenção"
        End If
        Set TblConsTeste = Nothing
    End If
    Set TblCons = Nothing
    '********************************************************************************************************************
    TxtConta = ""
    LblContaDescricao = ""
    '********************************************************************************************************************
    AjustaTotal
    '********************************************************************************************************************
    DispConta
    DispDesign
    '********************************************************************************************************************
End Sub
Private Sub Lista_DblClick()
    Sequencia = Mid(Lista.List(Lista.ListIndex), 5, 5)
    '********************************************************************************************************************
    SQL = " DELETE ContDlpaCta" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Linha = " + MSqlStr(TxtLinha) + Chr(13)
    SQL = SQL + " AND   Coluna = " + MSqlStr(TxtColuna) + Chr(13)
    SQL = SQL + " AND   Sequencia = " + MSqlStr(Sequencia) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '********************************************************************************************************************
    Lista.RemoveItem (Lista.ListIndex)
    '********************************************************************************************************************
End Sub
Private Sub DispConta()
    Lista.Clear
    If TxtLinha = "" Or TxtColuna = "" Then Exit Sub
    SQL = " SELECT C.Empresa,C.Linha,C.Coluna,C.Sequencia,C.PosNeg,C.Conta,C.ADCF,C.ATM,P.Classificacao,P.Descricao" + Chr(13)
    SQL = SQL + " FROM ContDlpaCta C,ContPlano P" + Chr(13)
    SQL = SQL + " WHERE C.Conta = P.Redutor" + Chr(13)
    SQL = SQL + " AND   C.Empresa = P.Empresa" + Chr(13)
    SQL = SQL + " AND   C.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   C.Linha = " + MSqlStr(TxtLinha) + Chr(13)
    SQL = SQL + " AND   C.Coluna = " + MSqlStr(TxtColuna) + Chr(13)
    SQL = SQL + " ORDER BY P.Classificacao"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        If TblCons("ADCF") = "A" Then OptVlr(0).Value = True
        If TblCons("ADCF") = "D" Then OptVlr(1).Value = True
        If TblCons("ADCF") = "C" Then OptVlr(2).Value = True
        If TblCons("ADCF") = "F" Then OptVlr(3).Value = True
        If TblCons("ATM") = "A" Then OptPer(0).Value = True
        If TblCons("ATM") = "T" Then OptPer(1).Value = True
        If TblCons("ATM") = "M" Then OptPer(2).Value = True
        While Not (TblCons.EOF)
              Lista.AddItem ("SEQ:" + TblCons("Sequencia") + " (" + TblCons("PosNeg") + ") ADCF:" + TblCons("ADCF") + " ATM:" + TblCons("ATM") + " " + TblCons("Classificacao") + " " + TblCons("Descricao"))
              TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
End Sub
Private Sub DispDesign()
        Dim ColOk(99) As String
        '********************************************************************************************************************
        ListaView.ListItems.Clear
        For A = 0 To ListaView.ColumnHeaders.Count - 1
            ListaView.ColumnHeaders.Remove (1)
        Next A
        '********************************************************************************************************************
        
        '********************************************************************************************************************
        ListaView.Height = 3915
        ListaView.ColumnHeaders.Add , , , 0, lvwColumnLeft
        ListaView.ColumnHeaders.Add , "LinhaColuna", "Linha e Coluna", 3000, lvwColumnLeft
        '********************************************************************************************************************
        SQL = " DELETE ContDlpaCta" + Chr(13)
        SQL = SQL + " WHERE (Empresa,MesAno,Coluna) IN ("
        SQL = SQL + "                            SELECT Empresa,MesAno,Coluna" + Chr(13)
        SQL = SQL + "                            FROM ContDlpaCol" + Chr(13)
        SQL = SQL + "                            WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
        SQL = SQL + "                            AND Descricao IS NULL" + Chr(13)
        SQL = SQL + "                           )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '********************************************************************************************************************
        SQL = " DELETE ContDlpaCol" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
        SQL = SQL + " AND Descricao IS NULL"
        AbreTabela.SqlSELECT (SQL)
        '********************************************************************************************************************
        SQL = " SELECT * FROM ContDlpaCol" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
        SQL = SQL + " ORDER BY Coluna"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                  ListaView.ColumnHeaders.Add , TblCons("Coluna") + "-" + MNull(TblCons("Descricao")), TblCons("Coluna") + "-" + MNull(TblCons("Descricao")), 1500, lvwColumnLeft
                  ColOk(TblCons("Coluna")) = TblCons("Coluna")
                  TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
        '********************************************************************************************************************
        On Error Resume Next
        '********************************************************************************************************************
        ListaView.View = lvwReport
        '********************************************************************************************************************
        ListaViewItem = 0
        SQL = " SELECT * FROM ContDlpaLin" + Chr(13)
        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
        SQL = SQL + " ORDER BY Linha"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                ListaViewItem = ListaViewItem + 1
                Set ItensListaView = ListaView.ListItems.Add(, , 0)
                ItensListaView.SubItems(1) = TblCons("Linha") + "-" + MNull(TblCons("Descricao"))
                ItensListaView.ListSubItems(1).ForeColor = vbRed
                For A = 1 To 99
                    If ColOk(A) <> "" Then
                        SQL = " SELECT COUNT(*) FROM ContDlpaCta" + Chr(13)
                        SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                        SQL = SQL + " AND   Linha = " + MSqlStr(PFormat(ListaViewItem, "###")) + Chr(13)
                        SQL = SQL + " AND   Coluna = " + MSqlStr(ColOk(A)) + Chr(13)
                        Set TblConsCta = AbreTabela.SqlSELECT(SQL)
                        If TblConsCta(0) <> 0 Then
                            ItensListaView.SubItems(A + 1) = "L:" + PFormat(ListaViewItem, "###") + " C:" + ColOk(A) + " OK"
                            ItensListaView.ListSubItems(A + 1).ForeColor = &HC000&
                        Else
                            ItensListaView.SubItems(A + 1) = "L:" + PFormat(ListaViewItem, "###") + " C:" + ColOk(A)
                            ItensListaView.ListSubItems(A + 1).ForeColor = vbBlack
                        End If
                        Set TblConsCta = Nothing
                    End If
                Next A
                TblCons.MoveNext
            Wend
        End If
        Set TblCons = Nothing
End Sub
Private Sub DispRefresh()
    Dim ColOk(99) As String
    '****************************************************************************************************************************
    ListaView.ListItems.Clear
    For A = 0 To ListaView.ColumnHeaders.Count - 1
        ListaView.ColumnHeaders.Remove (1)
    Next A
    '****************************************************************************************************************************
    ListaView.Height = 5600
    ListaView.ColumnHeaders.Add , , , 0, lvwColumnLeft
    ListaView.ColumnHeaders.Add , "LinhaColuna", "Linha e Coluna", 3000, lvwColumnLeft
    '****************************************************************************************************************************
    SQL = " SELECT * FROM ContDlpaCol" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " ORDER BY Coluna"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaView.ColumnHeaders.Add , TblCons("Coluna") + "-" + MNull(TblCons("Descricao")), TblCons("Coluna") + "-" + MNull(TblCons("Descricao")), 1500, lvwColumnRight
            ColOk(TblCons("Coluna")) = TblCons("Coluna")
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    ListaView.View = lvwReport
    '****************************************************************************************************************************
    ListaViewItem = 0
    SQL = " SELECT * FROM ContDlpaLin" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " ORDER BY Linha"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaViewItem = ListaViewItem + 1
            Set ItensListaView = ListaView.ListItems.Add(, , 0)
            ItensListaView.SubItems(1) = TblCons("Linha") + "-" + MNull(TblCons("Descricao"))
            ItensListaView.ListSubItems(1).ForeColor = vbRed
            For A = 1 To 99
                If ColOk(A) <> "" Then
                    SQL = " SELECT * FROM ContDlpaCta" + Chr(13)
                    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
                    SQL = SQL + " AND   Linha = " + MSqlStr(PFormat(ListaViewItem, "###")) + Chr(13)
                    SQL = SQL + " AND   Coluna = " + MSqlStr(ColOk(A)) + Chr(13)
                    Set TblConsCta = AbreTabela.SqlSELECT(SQL)
                    If Not (TblConsCta.EOF) Then
                        TblConsCta.MoveFirst
                        Total = 0
                        While Not (TblConsCta.EOF)
                            PosNeg = TblConsCta("PosNeg")
                            Conta = TblConsCta("Conta")
                            ADCF = TblConsCta("ADCF")
                            ATM = TblConsCta("ATM")
                            '****************************************************************************************************
                            SQL = " SELECT Classificacao" + Chr(13)
                            SQL = SQL + " FROM ContPlano" + Chr(13)
                            SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                            SQL = SQL + " AND   Redutor = " + MSqlStr(Conta) + Chr(13)
                            Set TblConsCla = AbreTabela.SqlSELECT(SQL)
                            Classificacao = Trim(TblConsCla("Classificacao"))
                            ClassificacaoGr = CStr(Len(Classificacao))
                            Set TblConsCla = Nothing
                            '****************************************************************************************************
                            SQL = " SELECT SUM(Valor) AS Valor" + Chr(13)
                            SQL = SQL + " FROM (" + Chr(13)
                            '****************************************************************************************************
                            '********************* ANTERIOR *********************************************************************
                            '****************************************************************************************************
                            If ADCF = "A" Then
                                SQL = SQL + "       SELECT SaldoInicial AS Valor" + Chr(13)
                            End If
                            '****************************************************************************************************
                            '********************* DEBITO ***********************************************************************
                            '****************************************************************************************************
                            If ADCF = "D" Then
                                SQL = SQL + "       SELECT Debito AS Valor" + Chr(13)
                            End If
                            '****************************************************************************************************
                            '********************* CREDITO **********************************************************************
                            '****************************************************************************************************
                            If ADCF = "C" Then
                                SQL = SQL + "       SELECT Credito AS Valor" + Chr(13)
                            End If
                            '****************************************************************************************************
                            '********************* FINAL ************************************************************************
                            '****************************************************************************************************
                            If ADCF = "F" Then
                                SQL = SQL + "       SELECT SaldoFinal AS Valor" + Chr(13)
                            End If
                            '****************************************************************************************************
                            SQL = SQL + "       FROM ContPlanoSaldo" + Chr(13)
                            SQL = SQL + "       WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                            SQL = SQL + "       AND   Elementar = " + MSqlStr("E") + Chr(13)
                            SQL = SQL + "       AND   SUBSTR(Classificacao,1," + ClassificacaoGr + ") = " + MSqlStr(Classificacao) + Chr(13)
                            '****************************************************************************************************
                            '********************** MES-ANO *********************************************************************
                            '****************************************************************************************************
                            Mes = Format(TblWorkEmp("Data"), "MM")
                            Ano = Format(TblWorkEmp("Data"), "YY")
                            '****************************************************************************************************
                            '********************* ANTERIOR *********************************************************************
                            '****************************************************************************************************
                            If ADCF = "A" And ATM = "A" Then
                                SQL = SQL + "       AND   MesAno = '01??'" + Chr(13)
                            End If
                            If ADCF = "A" And ATM = "T" Then
                                
                                If MIf(Mes, "01,02,03") = True Then
                                    SQL = SQL + "       AND   MesAno = '01??'" + Chr(13)
                                End If
                                If MIf(Mes, "04,05,06") = True Then
                                    SQL = SQL + "       AND   MesAno = '04??'" + Chr(13)
                                End If
                                If MIf(Mes, "07,08,09") = True Then
                                    SQL = SQL + "       AND   MesAno = '07??'" + Chr(13)
                                End If
                                If MIf(Mes, "10,11,12") = True Then
                                    SQL = SQL + "       AND   MesAno = '10??'" + Chr(13)
                                End If
                            End If
                            If ADCF = "A" And ATM = "M" Then
                                SQL = SQL + "       AND   MesAno = '" + Mes + "??'" + Chr(13)
                            End If
                            '****************************************************************************************************
                            '********************* DEBITO ***********************************************************************
                            '****************************************************************************************************
                            If ADCF = "D" And ATM = "A" Then
                                SQL = SQL + "       AND   MesAno IN ('01??','02??','03??','04??','05??','06??','07??','08??','09??','10??','11??','12??')" + Chr(13)
                            End If
                            If ADCF = "D" And ATM = "T" Then
                                If MIf(Mes, "01,02,03") = True Then
                                    SQL = SQL + "       AND   MesAno IN ('01??','02??','03??')" + Chr(13)
                                End If
                                If MIf(Mes, "04,05,06") = True Then
                                    SQL = SQL + "       AND   MesAno IN ('04??','05??','06??')" + Chr(13)
                                End If
                                If MIf(Mes, "07,08,09") = True Then
                                    SQL = SQL + "       AND   MesAno IN ('07??','08??','09??')" + Chr(13)
                                End If
                                If MIf(Mes, "10,11,12") = True Then
                                    SQL = SQL + "       AND   MesAno IN ('10??','11??','12??')" + Chr(13)
                                End If
                            End If
                            If ADCF = "D" And ATM = "M" Then
                                SQL = SQL + "       AND   MesAno = '" + Mes + "??'" + Chr(13)
                            End If
                            '****************************************************************************************************
                            '********************* CREDITO **********************************************************************
                            '****************************************************************************************************
                            If ADCF = "C" And ATM = "A" Then
                                SQL = SQL + "       AND   MesAno IN ('01??','02??','03??','04??','05??','06??','07??','08??','09??','10??','11??','12??')" + Chr(13)
                            End If
                            If ADCF = "C" And ATM = "T" Then
                                If MIf(Mes, "01,02,03") = True Then
                                    SQL = SQL + "       AND   MesAno IN ('01??','02??','03??')" + Chr(13)
                                End If
                                If MIf(Mes, "04,05,06") = True Then
                                    SQL = SQL + "       AND   MesAno IN ('04??','05??','06??')" + Chr(13)
                                End If
                                If MIf(Mes, "07,08,09") = True Then
                                    SQL = SQL + "       AND   MesAno IN ('07??','08??','09??')" + Chr(13)
                                End If
                                If MIf(Mes, "10,11,12") = True Then
                                    SQL = SQL + "       AND   MesAno IN ('10??','11??','12??')" + Chr(13)
                                End If
                            End If
                            If ADCF = "C" And ATM = "M" Then
                                SQL = SQL + "       AND   MesAno = '" + Mes + "??'" + Chr(13)
                            End If
                            '****************************************************************************************************
                            '********************* FINAL ************************************************************************
                            '****************************************************************************************************
                            If ADCF = "F" And ATM = "A" Then
                                SQL = SQL + "       AND   MesAno = '12??'" + Chr(13)
                            End If
                            If ADCF = "F" And ATM = "T" Then
                                If MIf(Mes, "01,02,03") = True Then
                                    SQL = SQL + "       AND   MesAno = '03??'" + Chr(13)
                                End If
                                If MIf(Mes, "04,05,06") = True Then
                                    SQL = SQL + "       AND   MesAno = '06??'" + Chr(13)
                                End If
                                If MIf(Mes, "07,08,09") = True Then
                                    SQL = SQL + "       AND   MesAno = '09??'" + Chr(13)
                                End If
                                If MIf(Mes, "10,11,12") = True Then
                                    SQL = SQL + "       AND   MesAno = '12??'" + Chr(13)
                                End If
                            End If
                            If ADCF = "A" And ATM = "M" Then
                                SQL = SQL + "       AND   MesAno = '" + Mes + "??'" + Chr(13)
                            End If
                            '****************************************************************************************************
                            SQL = SQL + "      )"
                            '****************************************************************************************************
                            SQL = Replace(SQL, "??", Ano)
                            '****************************************************************************************************
                            Set TblConsVlr = AbreTabela.SqlSELECT(SQL)
                            If PosNeg = "+" Then
                                Total = Total + MVal(TblConsVlr("Valor"))
                            Else
                                Total = Total - MVal(TblConsVlr("Valor"))
                            End If
                            Set TblConsVlr = Nothing
                            TblConsCta.MoveNext
                        Wend
                        '********************************************************************************************************
                        ItensListaView.SubItems(A + 1) = PFormat(Abs(Total), "999.999.99#,##") + " " + MDC(Total)
                        ItensListaView.ListSubItems(A + 1).ForeColor = &H80000012
                        '********************************************************************************************************
                    End If
                    Set TblConsCta = Nothing
                End If
            Next A
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
End Sub
Private Sub ImpVideo()
    SQL = " SELECT * FROM CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsEmp = AbreTabela.SqlSELECT(SQL)
    Empresa = TblWorkEmp("Empresa") + "-" + TblConsEmp("Nome")
    Titulo = "DEMONSTRAÇÃO DO DLPA"
    Set TblConsEmp = AbreTabela.SqlSELECT(SQL)
    '***********************************************************************************************************************
    Open PastaLinner + "Video" For Output As #1
    '***********************************************************************************************************************
    Ms = "*" + String(40, "*")
    For A = 3 To ListaView.ColumnHeaders.Count
        TxtCol = ListaView.ColumnHeaders(A)
        If Len(TxtCol) < 20 Then
           Ms = Ms + "*" + String(20 - 3, "*")
        Else
           Ms = Ms + "*" + String(Len(TxtCol) - 3, "*") + "*"
        End If
    Next A
    Ms = Ms + "*"
    '***********************************************************************************************************************
    Titulo = "*" + MLeftSt(Empresa, 50) + MCenterSt(Titulo, Len(Ms) - 62) + Format(TblWorkEmp("Data"), "DD/MM/YYYY") + "*"
    '***********************************************************************************************************************
    Print #1, Ms
    Print #1, Titulo
    Print #1, Ms
    '***********************************************************************************************************************
    Print #1, "*"; String(40, " ");
    For A = 3 To ListaView.ColumnHeaders.Count
        TxtCol = ListaView.ColumnHeaders(A)
        If Len(TxtCol) < 20 Then
           Print #1, "*"; MRightSt(Mid(TxtCol, 4), 20 - 3);
        Else
           Print #1, "*"; MRightSt(TxtCol, Len(TxtCol) - 3); " ";
        End If
    Next A
    Print #1, "*"
    '***********************************************************************************************************************
    Print #1, Ms
    '***********************************************************************************************************************
    For AL = 1 To ListaView.ListItems.Count
        For AC = 1 To ListaView.ColumnHeaders.Count - 1
          TxtCol = ListaView.ColumnHeaders(AC + 1)
          TxtDad = ListaView.ListItems(AL).SubItems(AC)
          If AC = 1 Then
             Print #1, "*"; MLeftSt(Mid(TxtDad, 5), 40);
          Else
            If Len(TxtCol) < 20 Then
               Print #1, "*"; MRightSt(TxtDad, 19 - 3); " ";
            Else
               Print #1, "*"; MRightSt(TxtDad, Len(TxtCol) - 3); " ";
            End If
          End If
        Next AC
        Print #1, "*"
    Next AL
    '***********************************************************************************************************************
    Print #1, Ms
    '***********************************************************************************************************************
    Close
    RetVal = Shell("Notepad " + PastaLinner + "Video", vbMaximizedFocus)
''    '****************************************************************************************************************************
''    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn ELSE Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
''    Imprimir.ReportFileName = CaminhoRelatorio + "ContEconomico.Rpt"
''    Imprimir.WindowTitle = Titulo
''    Screen.MousePointer = 0
''    Me.Caption = Titulo
''    Imprimir.Action = 1
''    '****************************************************************************************************************************
''    Screen.MousePointer = 0

End Sub
Private Sub AjustaTotal()
    '****************************************************************************************************************************
    SQL = " DELETE ContDlpaCta WHERE Coluna >= " + MSqlStr("02") + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DELETE ContDlpaCol WHERE (Coluna >= " + MSqlStr("02") + " OR (Coluna = " + MSqlStr("01") + " AND Descricao = " + MSqlStr(UCase("Total")) + "))" + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT * FROM ContDlpaCol" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Coluna = " + MSqlStr("01")
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       SQL = " INSERT INTO ContDlpaCol (" + Chr(13)
       SQL = SQL + " Empresa   ," + Chr(13)
       SQL = SQL + " MesAno    ," + Chr(13)
       SQL = SQL + " Coluna    ," + Chr(13)
       SQL = SQL + " Conta     ," + Chr(13)
       SQL = SQL + " Descricao )" + Chr(13)
       SQL = SQL + " SELECT" + Chr(13)
       SQL = SQL + " Empresa" + "," + Chr(13)
       SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + "," + Chr(13)
       SQL = SQL + MSqlStr("02") + "," + Chr(13)
       SQL = SQL + " Conta" + "," + Chr(13)
       SQL = SQL + MSqlStr("TOTAL") + Chr(13)
       SQL = SQL + " FROM ContDlpaCol" + Chr(13)
       SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
       SQL = SQL + " AND   Coluna = " + MSqlStr("01")
       AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '***********************************************************************************************************************
    SQL = " INSERT INTO ContDlpaCta (" + Chr(13)
    SQL = SQL + " Empresa   ," + Chr(13)
    SQL = SQL + " MesAno    ," + Chr(13)
    SQL = SQL + " Linha    ," + Chr(13)
    SQL = SQL + " Coluna    ," + Chr(13)
    SQL = SQL + " Sequencia     ," + Chr(13)
    SQL = SQL + " PosNeg     ," + Chr(13)
    SQL = SQL + " Conta     ," + Chr(13)
    SQL = SQL + " ADCF     ," + Chr(13)
    SQL = SQL + " Atm )" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " Empresa" + "," + Chr(13)
    SQL = SQL + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + "," + Chr(13)
    SQL = SQL + " Linha" + "," + Chr(13)
    SQL = SQL + MSqlStr("02") + "," + Chr(13)
    SQL = SQL + " Sequencia" + "," + Chr(13)
    SQL = SQL + " PosNeg" + "," + Chr(13)
    SQL = SQL + " Conta" + "," + Chr(13)
    SQL = SQL + " ADCF" + "," + Chr(13)
    SQL = SQL + " Atm" + Chr(13)
    SQL = SQL + " FROM ContDlpaCta" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + " AND MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + " AND   Coluna = " + MSqlStr("01")
    '***********************************************************************************************************************
End Sub
Public Function MIf(ByVal TxtObjeto As String, ByVal Analise As String, Optional ByVal Ou_Entre As String = "O", Optional ByVal Str_Num_Dat As String = "S") As Boolean
   Dim MIfMin As String
   Dim MIfMax As String
    If Left(Ou_Entre, 1) = "O" Then
        If TxtObjeto = "" And InStr(UCase(Analise), UCase("Nulo")) <> 0 Then
            MIf = True
            Exit Function
        End If
        If TxtObjeto <> "" And InStr(Analise, TxtObjeto) <> 0 Then
           MIf = True
        Else
           MIf = False
        End If
        Exit Function
    End If
    If Left(Ou_Entre, 1) = "E" Then
       MIfMin = MLeft(Analise, ",")
       MIfMax = MRight(Analise, ",")
       MIf = False
       If Txt_Vr_Dt = "S" Then
          If TxtCfop >= MIfMin And TxtCfop <= MIfMax Then MIf = True
       End If
       If Txt_Vr_Dt = "N" Then
          If MVal(TxtCfop) >= MVal(MIfMin) And MVal(TxtCfop) <= MVal(MIfMax) Then MIf = True
       End If
       If Txt_Vr_Dt = "D" Then
          If CDate(TxtCfop) >= CDate(MIfMin) And CDate(TxtCfop) <= CDate(MIfMax) Then MIf = True
       End If
       Exit Function
    End If
End Function
