VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivEstEfetivar 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Ajuste de Saldos de Estoques "
   ClientHeight    =   6300
   ClientLeft      =   45
   ClientTop       =   435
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
   Icon            =   "FrmLivEstEfetivar.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6300
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6390
      Left            =   60
      TabIndex        =   0
      Top             =   0
      Width           =   11505
      _Version        =   65536
      _ExtentX        =   20294
      _ExtentY        =   11271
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
      Begin VB.Frame FrameGeral 
         Height          =   6075
         Left            =   60
         TabIndex        =   3
         Top             =   150
         Width           =   11280
         Begin Threed.SSFrame SSFrame2 
            Height          =   4905
            Left            =   150
            TabIndex        =   1
            Top             =   120
            Width           =   5295
            _Version        =   65536
            _ExtentX        =   9340
            _ExtentY        =   8652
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
            Begin VBUProgressBarControl.VBUProgress Termometro 
               Height          =   300
               Left            =   270
               Top             =   4410
               Visible         =   0   'False
               Width           =   4695
               _ExtentX        =   8281
               _ExtentY        =   529
               BackColor       =   15790335
               ForeColor       =   0
               BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
                  Name            =   "Arial"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               FillColor       =   255
               Picture         =   "FrmLivEstEfetivar.frx":08CA
               FillStyle       =   1
               Value           =   50
               CaptionStyle    =   1
            End
            Begin VB.Image Image2 
               BorderStyle     =   1  'Fixed Single
               Height          =   1995
               Left            =   1600
               Picture         =   "FrmLivEstEfetivar.frx":08E6
               Stretch         =   -1  'True
               Top             =   1290
               Width           =   1995
            End
            Begin VB.Line Line1 
               BorderColor     =   &H80000005&
               X1              =   30
               X2              =   5280
               Y1              =   1140
               Y2              =   1140
            End
            Begin VB.Label LblTit 
               Alignment       =   2  'Center
               Caption         =   "Esta rotina Ajusta as movimentações dos  Estoques Fiscais."
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00800000&
               Height          =   735
               Left            =   120
               TabIndex        =   2
               Top             =   330
               Width           =   5085
            End
         End
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   3000
            Left            =   7000
            Picture         =   "FrmLivEstEfetivar.frx":17F1
            Stretch         =   -1  'True
            Top             =   1000
            Width           =   3000
         End
      End
   End
End
Attribute VB_Name = "FrmLivEstEfetivar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim PerIni As String
Dim PerFim As String
Dim cmd As New ADODB.Command
Private Sub Form_Load()
     '****************************************************************************************************************************
     ServerOk = "OK"
     Me.Height = 6885
     Me.Width = 11595
     Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
     '****************************************************************************************************************************
     Me.Show
     '****************************************************************************************************************************
     AjusteAgora
End Sub
Private Sub AjusteAgora()
    Arquivo.Close
    Main
    '****************************************************************************************************************************
    Me.Caption = "Selecionando Produtos para Ajustes ...": DoEvents
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_LivEstMovimentoFlagTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivEstMovimentoFlagTmp AS" + Chr(13)
    SQL = SQL + " SELECT * FROM LivEstMovimentoFlag" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " ORDER BY Produto"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT * FROM " + "T" + UsuarioCodigo + "_LivEstMovimentoFlagTmp" + Chr(13)
    SQL = SQL + " ORDER BY Produto"
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set Parametro1 = Comando.CreateParameter("EMPRESA", adVarChar, adParamInput, 2)
    Set Parametro2 = Comando.CreateParameter("PRODUTO", adVarChar, adParamInput, 7)
    Set Parametro3 = Comando.CreateParameter("DATA", adVarChar, adParamInput, 10)
    SQL_PB = "AjustarEstoque"
    Comando.ActiveConnection = Arquivo
    Comando.CommandText = SQL_PB
    Comando.Parameters.Append Parametro1
    Comando.Parameters.Append Parametro2
    Comando.Parameters.Append Parametro3
    Set TblAjuste = AbreTabela.SqlSELECT(SQL)
    If Not (TblAjuste.EOF) Then
        TblAjuste.MoveFirst
        While Not (TblAjuste.EOF)
            '****************************************************************************************************************************
            Me.Caption = "Ajustando Saldos do Produto  ... " + TblAjuste("Produto"): DoEvents
            '****************************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '****************************************************************************************************************************
           'Call AjustarEstoque("LivEstMovimento", TblWorkEmp("Empresa"), TblAjuste("Produto"), TblAjuste("Data"))
            SQL_PB = "AjustarEstoque"
            With Comando
                .Parameters(0).Value = TblWorkEmp("Empresa")
                .Parameters(1).Value = TblAjuste("Produto")
                .Parameters(2).Value = TblAjuste("Data")
                .CommandType = adCmdStoredProc
                .Execute
            End With
            '****************************************************************************************************************************
            TblAjuste.MoveNext
        Wend
    End If
    '************************************************************************************************************************************
    SQL = " DELETE LivEstMovimentoFlag" + Chr(13)
    SQL = SQL + " WHERE (Empresa,Produto,Data) IN (SELECT Empresa,Produto,Data FROM " + "T" + UsuarioCodigo + "_LivEstMovimentoFlagTmp)"
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************************
    Termometro.Value = Termometro.Max
    '************************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Unload Me
End Sub
'*********************************************************************************************************************************
Private Sub Form_Unload(Cancel As Integer)
   ServerOk = ""
End Sub



