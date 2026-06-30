VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Begin VB.Form FrmContEfetivacao 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Efetivação de Lançamentos"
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
   Icon            =   "FrmContContEfetivacao.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   90
      TabIndex        =   0
      Top             =   60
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
      Begin VB.CommandButton CmdCancel 
         Height          =   900
         Left            =   6500
         Picture         =   "FrmContContEfetivacao.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Cancelar/Sair"
         Top             =   5200
         Width           =   4000
      End
      Begin VB.CommandButton CmdOK 
         Height          =   900
         Left            =   810
         Picture         =   "FrmContContEfetivacao.frx":1194
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Bloquear/Desbloquear"
         Top             =   5200
         Width           =   4000
      End
      Begin Threed.SSFrame FraCod 
         Height          =   4500
         Left            =   630
         TabIndex        =   1
         Top             =   330
         Width           =   10005
         _Version        =   65536
         _ExtentX        =   17648
         _ExtentY        =   7937
         _StockProps     =   14
         ForeColor       =   -2147483633
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.OptionButton OptBlq 
            Caption         =   "Desbloqueio"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00008000&
            Height          =   285
            Index           =   1
            Left            =   7500
            TabIndex        =   8
            Top             =   3795
            Width           =   2000
         End
         Begin VB.OptionButton OptBlq 
            Caption         =   "Bloqueio"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   285
            Index           =   0
            Left            =   7500
            TabIndex        =   7
            Top             =   3360
            Width           =   2000
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackColor       =   &H000000C0&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "MES/ANO"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   15.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   390
            Left            =   7200
            TabIndex        =   10
            Top             =   2190
            Width           =   2475
         End
         Begin VB.Label LblMesAno 
            Alignment       =   2  'Center
            BackColor       =   &H00C0FFFF&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "00/0000"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   14.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   420
            Left            =   7200
            TabIndex        =   9
            Top             =   2565
            Width           =   2475
         End
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   1920
            Index           =   1
            Left            =   7725
            Picture         =   "FrmContContEfetivacao.frx":1A5E
            Stretch         =   -1  'True
            Top             =   135
            Width           =   1935
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Mes/Ano   Registros         Mes/Ano   Registros"
            ForeColor       =   &H000000C0&
            Height          =   210
            Left            =   500
            TabIndex        =   6
            Top             =   1080
            Width           =   3345
         End
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   870
            Index           =   0
            Left            =   180
            Picture         =   "FrmContContEfetivacao.frx":78D1
            Stretch         =   -1  'True
            Top             =   120
            Width           =   990
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            Caption         =   "ESTA ROTINA EFETIVA OS LANÇAMENTOS IMPOSSIBILITANDO-OS DE SEREM EXCLUIDOS E/OU ALTERADOS"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00400040&
            Height          =   915
            Left            =   2490
            TabIndex        =   5
            Top             =   120
            Width           =   5235
         End
         Begin VB.Label LblMens 
            Caption         =   "LblMens"
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   2760
            Left            =   510
            TabIndex        =   4
            Top             =   1290
            Width           =   3465
         End
      End
   End
End
Attribute VB_Name = "FrmContEfetivacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Titulo As String
Private Sub Form_Load()
   '******************************************************
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
   '******************************************************
          SQL = " SELECT * FROM (" + Chr(13)
    SQL = SQL + "                SELECT TO_CHAR(Data,'MM/YYYY') AS MMAA, Count(*) AS Qtd FROM ContLancamento " + Chr(13)
    SQL = SQL + "                WHERE Efetivado IS NULL" + Chr(13)
    SQL = SQL + "                AND   Empresa  =  " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                GROUP BY TO_CHAR(Data,'MM/YYYY')" + Chr(13)
    SQL = SQL + "               ) A" + Chr(13)
    SQL = SQL + " ORDER BY  SUBSTR(MMAA,3),SUBSTR(MMAA,1,2)"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    LblMens = ""
    Lin% = 0
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            LblMens = LblMens + TblCons("MMAA") + MFormat(TblCons("Qtd"), "99999#")
            Lin% = Lin% + 1
            If Lin% = 2 Then
                LblMens = LblMens + vbCrLf: Lin% = 0
            Else
                LblMens = LblMens + "     "
            End If
            TblCons.MoveNext
        Wend
    Else
        MsgBox "Não Existe Lançamentos Contábeis...", vbInformation, "Mensagem.."
    End If
    Set TblCons = Nothing
    '******************************************************
    LblMesAno = Format(TblWorkEmp("Data"), "MM/YYYY")
    '******************************************************
End Sub
Private Sub CmdOK_Click()
    If OptBlq(0).Value = False And OptBlq(1).Value = False Then
        Me.Hide
        MsgBox "Selecione pelo menos uma Opção ...", vbExclamation, "Atenção"
        Me.Show
        Exit Sub
    End If
    If OptBlq(0).Value = True Then
        Me.Hide
        Msg = MsgBox("Deseja realmente Bloqueá-los agora  ???", vbExclamation + vbYesNo, "Atenção!")
        Me.Show: DoEvents
        If Msg = vbYes Then
            Screen.MousePointer = vbHourglass
            SQL = "SELECT Associacao AS Empresa FROM CadEmpresaGrupo WHERE Sistema = 'CONTABILIDADE'"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
               TblCons.MoveFirst
               While Not (TblCons.EOF)
                    SQL = "UPDATE  ContLancamento SET  " + Chr(13)
                    SQL = SQL + " Efetivado = " + MSqlStr("X") + Chr(13)
                    SQL = SQL + " WHERE  Efetivado IS NULL" + Chr(13)
                    SQL = SQL + " AND Empresa  =  " + MSqlStr(TblCons("Empresa")) + Chr(13)
                    SQL = SQL + " AND Data " + MSqlDatBt(MDataPri(LblMesAno), MDataUlt(LblMesAno))
                    AbreTabela.SqlSELECT (SQL)
                    '******************************************************
                    SQL = "DELETE ContFechaSuperus" + Chr(13)
                    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblCons("Empresa")) + Chr(13)
                    SQL = SQL + " AND   MesAno = " + MSqlStr(Format(MDataPri(LblMesAno), "MMYYYY"))
                    AbreTabela.SqlSELECT (SQL)
                    '******************************************************
                    SQL = "INSERT INTO ContFechaSuperus (Empresa,MesAno)" + Chr(13)
                    SQL = SQL + " VALUES (" + Chr(13)
                    SQL = SQL + MSqlStr(TblCons("Empresa")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(Format(MDataPri(LblMesAno), "MMYYYY")) + Chr(13)
                    SQL = SQL + ")"
                    AbreTabela.SqlSELECT (SQL)
                    '******************************************************
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
        End If
    Else
        Me.Hide
        Msg = MsgBox("Deseja realmente Desbloqueá-los agora  ???", vbExclamation + vbYesNo, "Atenção!")
        Me.Show: DoEvents
        If Msg = vbYes Then
            Screen.MousePointer = vbHourglass
            SQL = "SELECT Associacao AS Empresa FROM CadEmpresaGrupo WHERE Sistema = 'CONTABILIDADE'"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then
               TblCons.MoveFirst
               While Not (TblCons.EOF)
                    SQL = "UPDATE  ContLancamento SET  " + Chr(13)
                    SQL = SQL + " Efetivado = NULL" + Chr(13)
                    SQL = SQL + " WHERE  Efetivado IS NOT NULL" + Chr(13)
                    SQL = SQL + " AND Empresa  =  " + MSqlStr(TblCons("Empresa")) + Chr(13)
                    SQL = SQL + " AND Data " + MSqlDatBt(MDataPri(LblMesAno), MDataUlt(LblMesAno))
                    AbreTabela.SqlSELECT (SQL)
                    '******************************************************
                    SQL = "DELETE ContFechaSuperus" + Chr(13)
                    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblCons("Empresa")) + Chr(13)
                    SQL = SQL + " AND   MesAno = " + MSqlStr(Format(MDataPri(LblMesAno), "MMYYYY"))
                    AbreTabela.SqlSELECT (SQL)
                    '******************************************************
                    TblCons.MoveNext
                Wend
            End If
            Set TblCons = Nothing
        End If
    End If
    Screen.MousePointer = 0
    Unload Me
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
