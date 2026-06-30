VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmLivImportarSuperus 
   BorderStyle     =   0  'None
   Caption         =   "Efetivação das GEMS"
   ClientHeight    =   6495
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   11595
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmLivImportarSuperus.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6495
   ScaleWidth      =   11595
   ShowInTaskbar   =   0   'False
   Begin Threed.SSFrame FraImprimir 
      Height          =   6150
      Left            =   30
      TabIndex        =   0
      Top             =   330
      Width           =   11505
      _Version        =   65536
      _ExtentX        =   20294
      _ExtentY        =   10848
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
      Begin VB.Frame Frame1 
         Height          =   5900
         Left            =   100
         TabIndex        =   1
         Top             =   150
         Width           =   11370
         Begin VB.CommandButton CmdOK 
            Caption         =   "&Desbloquear"
            Height          =   800
            Left            =   250
            Picture         =   "FrmLivImportarSuperus.frx":08CA
            Style           =   1  'Graphical
            TabIndex        =   3
            Top             =   4800
            Width           =   5000
         End
         Begin VB.CommandButton CmdCancel 
            Caption         =   "&Cancelar"
            Height          =   800
            Left            =   6060
            Picture         =   "FrmLivImportarSuperus.frx":1194
            Style           =   1  'Graphical
            TabIndex        =   2
            Top             =   4800
            Width           =   5000
         End
         Begin Crystal.CrystalReport Imprimir 
            Left            =   5430
            Top             =   5310
            _ExtentX        =   741
            _ExtentY        =   741
            _Version        =   348160
            WindowControlBox=   -1  'True
            WindowMaxButton =   -1  'True
            WindowMinButton =   -1  'True
            WindowState     =   2
            PrintFileLinesPerPage=   60
            WindowShowSearchBtn=   -1  'True
            WindowShowPrintSetupBtn=   -1  'True
         End
         Begin Threed.SSFrame SSFrame2 
            Height          =   4530
            Left            =   60
            TabIndex        =   4
            Top             =   120
            Width           =   11250
            _Version        =   65536
            _ExtentX        =   19844
            _ExtentY        =   7990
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
            Begin VB.Label Label2 
               Alignment       =   2  'Center
               BackColor       =   &H8000000D&
               Caption         =   "Esta sendo Bloqueado pelo Usuário"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   9.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000005&
               Height          =   285
               Left            =   600
               TabIndex        =   8
               Top             =   3420
               Width           =   9800
            End
            Begin VB.Label LblUsuario 
               Alignment       =   2  'Center
               BackColor       =   &H000000FF&
               BorderStyle     =   1  'Fixed Single
               Caption         =   "LblUsuario"
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   12
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H80000005&
               Height          =   315
               Left            =   600
               TabIndex        =   7
               Top             =   3660
               Width           =   9810
            End
            Begin VB.Label Label1 
               Alignment       =   2  'Center
               Caption         =   $"FrmLivImportarSuperus.frx":1A5E
               BeginProperty Font 
                  Name            =   "Arial"
                  Size            =   15.75
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H000000FF&
               Height          =   1545
               Left            =   600
               TabIndex        =   5
               Top             =   570
               Width           =   9800
            End
         End
      End
   End
   Begin VB.Image Image1 
      Height          =   240
      Left            =   30
      Picture         =   "FrmLivImportarSuperus.frx":1B15
      Stretch         =   -1  'True
      Top             =   60
      Width           =   240
   End
   Begin VB.Label Label3 
      BackColor       =   &H8000000D&
      Caption         =   "Importador Dados Cadastrais Superus"
      ForeColor       =   &H80000005&
      Height          =   225
      Left            =   300
      TabIndex        =   6
      Top             =   60
      Width           =   11265
   End
End
Attribute VB_Name = "FrmLivImportarSuperus"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim EmpresaNota As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************
    SQL = "SELECT * FROM ImportarSuperus WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        If TblCons("Uso") = "X" Then
           LblUsuario = TblCons("Usuario")
           Set TblCons = Nothing
           Me.Show
        Else
            Unload Me
        End If
    Else
         Unload Me
    End If
End Sub
Private Sub CmdOk_Click()
  '******************************************************************************************
   SQL = "UPDATE ImportarSuperus" + " SET"
   SQL = SQL + " Uso = NULL,"
   SQL = SQL + " Usuario = NULL"
   SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
   AbreTabela.SqlSELECT (SQL)
   '******************************************************************************************
   Unload Me
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
     ServerOk = ""
End Sub
