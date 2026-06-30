VERSION 5.00
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmCodPessoas 
   Caption         =   "Registros Disponíveis Fornecedores/Destinatários"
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
   Icon            =   "FrmCodPessoas.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6375
      Left            =   30
      TabIndex        =   0
      Top             =   0
      Width           =   11415
      Begin VBUProgressBarControl.VBUProgress Termometro1 
         Height          =   315
         Left            =   930
         Top             =   4110
         Visible         =   0   'False
         Width           =   9645
         _ExtentX        =   17013
         _ExtentY        =   556
         ForeColor       =   -2147483639
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "FrmCodPessoas.frx":030A
         FillStyle       =   1
         Value           =   50
      End
      Begin VB.CommandButton CmdCancel 
         Height          =   800
         Left            =   6570
         Picture         =   "FrmCodPessoas.frx":0326
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   5100
         Width           =   4000
      End
      Begin VB.CommandButton CmdOK 
         Height          =   800
         Left            =   930
         Picture         =   "FrmCodPessoas.frx":0630
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   5130
         Width           =   4000
      End
      Begin VB.Label LblMens 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "LblMens"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Index           =   2
         Left            =   4680
         TabIndex        =   5
         Top             =   2610
         Width           =   1170
      End
      Begin VB.Label LblMens 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "LblMens"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Index           =   1
         Left            =   4650
         TabIndex        =   4
         Top             =   1620
         Width           =   1170
      End
      Begin VB.Label LblMens 
         Alignment       =   2  'Center
         AutoSize        =   -1  'True
         Caption         =   "LblMens"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   15.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Index           =   0
         Left            =   4650
         TabIndex        =   1
         Top             =   630
         Width           =   1170
      End
   End
End
Attribute VB_Name = "FrmCodPessoas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim QtdFor As Integer
Dim QtdDes As Integer
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    Ativar
End Sub
Private Sub Ativar()

    SQL = " SELECT COUNT(*) FROM CodPessoas WHERE Tipo = " + MSqlStr("FOR") + " AND Pessoas = 0 "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    LblMens(0) = "Fornecedores Disponíveis : " + CStr(TblCons(0))
    QtdFor = TblCons(0)
    Set TblCons = Nothing
   
    SQL = " SELECT COUNT(*) FROM CodPessoas WHERE Tipo = " + MSqlStr("DES") + " AND Pessoas = 0 "
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    LblMens(1) = "Destinatarios Disponíveis : " + CStr(TblCons(0))
    QtdDes = TblCons(0)
    Set TblCons = Nothing
    LblMens(2) = "Lendo Registro : " + Codigo: DoEvents
    
End Sub
Private Sub CmdOK_Click()
    Termometro1.Min = 1
    Termometro1.Max = 5000
    Termometro1.Value = 1
    Termometro1.Visible = True
    For A = 1 To 999999
        Termometro1.Value = QtdFor
        Codigo = PFormat(A, "#####-#")
        LblMens(2) = "Lendo Registro : " + Codigo: DoEvents
        '*************************************************************************************************************
        If QtdFor < 5000 Then
            SQL = " SELECT Codigo FROM CodPessoas WHERE Tipo = " + MSqlStr("FOR") + " AND Codigo = " + MSqlStr(Codigo)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                SQL = "INSERT INTO CodPessoas (Tipo,Codigo,Pessoas) VALUES ('FOR'," + MSqlStr(Codigo) + ",0)"
                AbreTabela.SqlSELECT (SQL)
                QtdFor = QtdFor + 1
                LblMens(0) = "Fornecedores Disponíveis : " + CStr(QtdFor): DoEvents
            End If
            Set TblCons = Nothing
        End If
        '*************************************************************************************************************
        If QtdDes < 5000 Then
            SQL = " SELECT Codigo FROM CodPessoas WHERE Tipo = " + MSqlStr("DES") + " AND Codigo = " + MSqlStr(Codigo)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                SQL = "INSERT INTO CodPessoas (Tipo,Codigo,Pessoas) VALUES ('DES'," + MSqlStr(Codigo) + ",0)"
                AbreTabela.SqlSELECT (SQL)
                QtdDes = QtdDes + 1
                LblMens(1) = "Destinatarios Disponíveis : " + CStr(QtdDes): DoEvents
            End If
            Set TblCons = Nothing
        End If
        '*************************************************************************************************************
        If QtdFor >= 5000 And QtdDes >= 5000 Then
           Termometro1.Visible = False
           Exit For
        End If
    Next A
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub





