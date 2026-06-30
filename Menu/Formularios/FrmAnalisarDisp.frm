VERSION 5.00
Begin VB.Form FrmAnalisarDisp 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Analisar Registros Disponíveis "
   ClientHeight    =   3900
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5115
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmAnalisarDisp.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3900
   ScaleWidth      =   5115
   WindowState     =   1  'Minimized
   Begin VB.Image Image2 
      Height          =   3855
      Left            =   0
      Picture         =   "FrmAnalisarDisp.frx":030A
      Stretch         =   -1  'True
      ToolTipText     =   "Refresh"
      Top             =   0
      Width           =   5085
   End
End
Attribute VB_Name = "FrmAnalisarDisp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    ServerOk = "OK"
    Move (Screen.Width - Width) / 2, (Screen.Height - Height) / 2 - 180
    Me.Show
    Analisar
End Sub
Private Sub Analisar()
    Dim Final As String
    Dim Okk As Boolean
    '****************************************************************************************************************************
    Okk = False
    '****************************************************************************************************************************
    If EmpresaFixa = "00" Then Okk = True
    If EmpresaFixa = "01" Then Okk = True
    '****************************************************************************************************************************
    'If EmpresaFixa = "01" And Time > "01:00:00" And Time < "06:00:00" Then Okk = True
    '****************************************************************************************************************************
    If Okk = True Then
        '************************************************************************************************************************
        Screen.MousePointer = vbHourglass
        '************************************************************************************************************************
        SQL = "SELECT * FROM RegDispTab" + Chr(13)
        SQL = SQL + " WHERE DatRefresh IN (SELECT MIN(DatRefresh) FROM RegDispTab)" + Chr(13)
        SQL = SQL + " AND TRUNC((SYSDATE - DatRefresh) * 60) > 3" + Chr(13)
        SQL = SQL + " AND ROWNUM = 1"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            '************************************************************************************************************************
            Registro = TblCons("Registro")
            '************************************************************************************************************************
            Tabela = TblCons("Tabela")
            Empresa = TblCons("Empresa")
            '************************************************************************************************************************
            Me.Caption = Tabela + " " + Empresa: DoEvents
            '************************************************************************************************************************
            EmpReg = MNull(TblCons("EmpReg"))
            If EmpReg = "S" Then
                Call PSqlRegSeq(Tabela, Empresa, True, "Z")
            Else
                Call PSqlRegSeq(Tabela, Empresa, False, "Z")
            End If
            '************************************************************************************************************************
            SQL = "UPDATE RegDispTab SET " + Chr(13)
            SQL = SQL + " DatRefresh = SYSDATE" + Chr(13)
            SQL = SQL + " WHERE Registro = " + MSqlStr(Registro)
            AbreTabela.SqlSELECT (SQL)
        End If
        '************************************************************************************************************************
        Screen.MousePointer = 0
        '************************************************************************************************************************
    End If
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
