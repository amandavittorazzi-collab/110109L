VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmLivOperRxSuperusLib 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Importações de Lançamentos Fiscais-Superus"
   ClientHeight    =   6375
   ClientLeft      =   45
   ClientTop       =   390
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
   Icon            =   "FrmLivOperRxSuperusLib.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin Threed.SSFrame FraImprimir 
      Height          =   6800
      Left            =   30
      TabIndex        =   0
      Top             =   0
      Width           =   11505
      _Version        =   65536
      _ExtentX        =   20294
      _ExtentY        =   11994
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
            Picture         =   "FrmLivOperRxSuperusLib.frx":08CA
            Style           =   1  'Graphical
            TabIndex        =   3
            Top             =   4800
            Width           =   5000
         End
         Begin VB.CommandButton CmdCancel 
            Caption         =   "&Sair"
            Height          =   800
            Left            =   6060
            Picture         =   "FrmLivOperRxSuperusLib.frx":1194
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
            Begin VB.ListBox Lista 
               BeginProperty Font 
                  Name            =   "Lucida Console"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   1380
               Left            =   250
               TabIndex        =   7
               Top             =   2250
               Width           =   7750
            End
            Begin VB.Image Image2 
               BorderStyle     =   1  'Fixed Single
               Height          =   2505
               Left            =   8220
               Picture         =   "FrmLivOperRxSuperusLib.frx":149E
               Stretch         =   -1  'True
               Top             =   1500
               Width           =   2685
            End
            Begin VB.Label Label2 
               Alignment       =   2  'Center
               BackColor       =   &H80000002&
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
               Left            =   250
               TabIndex        =   6
               Top             =   1890
               Width           =   7750
            End
            Begin VB.Label Label1 
               Alignment       =   2  'Center
               Caption         =   $"FrmLivOperRxSuperusLib.frx":903F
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
               Height          =   1545
               Left            =   600
               TabIndex        =   5
               Top             =   570
               Width           =   9800
            End
         End
      End
   End
End
Attribute VB_Name = "FrmLivOperRxSuperusLib"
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
    Carregar
    '****************************************************************************************************************************
End Sub
Private Sub Carregar()
    '****************************************************************************************************************************
    Lista.Clear
    '****************************************************************************************************************************
    SQL = "  SELECT * FROM LivOperRxSuperusLib" + Chr(13)
    SQL = SQL + "  ORDER BY Usuario,Codigo,Empresa"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
       TblCons.MoveFirst
       While Not (TblCons.EOF)
            Codigo = TblCons("Codigo")
            Usuario = TblCons("Usuario")
            Empresa = TblCons("Empresa")
            Data = Format(TblCons("Data"), "DD/MM/YYYY")
            Hora = TblCons("Hora")
            If Codigo = "000" Then Sistema = "CADASTRO      "
            If Codigo = "001" Then Sistema = "ENTRADAS-GEMS "
            If Codigo = "002" Then Sistema = "FATURAMENTO   "
            If Codigo = "003" Then Sistema = "VENDA-ECF/SAT "
            If Codigo = "004" Then Sistema = "MIPS-GEMS     "
            If Codigo = "005" Then Sistema = "CARTÕES       "
            If Codigo = "006" Then Sistema = "INVENTÁRIO    "
            Lista.AddItem (Codigo + "-" + Sistema + "INICIADO:" + Data + "-" + Hora + " Empresa " + Empresa + " POR " + Usuario)
          TblCons.MoveNext
       Wend
    End If
    '****************************************************************************************************************************
    Set TblCons = Nothing
    '****************************************************************************************************************************
End Sub
Private Sub CmdOk_Click()
    For ALoop = 0 To Lista.ListCount - 1
        '*************************************************************************************************************************
        Codigo = Left(Lista.List(ALoop), 3)
        Empresa = Mid(Lista.List(ALoop), 53, 2)
        Usuario = Mid(Lista.List(ALoop), 60)
        '*************************************************************************************************************************
        SQL = "  DELETE LivOperRxSuperusLib" + Chr(13)
        SQL = SQL + "  WHERE Codigo = " + MSqlStr(Codigo) + Chr(13)
        SQL = SQL + "  AND   Empresa = " + MSqlStr(Empresa) + Chr(13)
        SQL = SQL + "  AND   Usuario = " + MSqlStr(Usuario) + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '*************************************************************************************************************************
        DoEvents
        '*************************************************************************************************************************
    Next ALoop
    '*****************************************************************************************************************************
    Carregar
    '*****************************************************************************************************************************
End Sub


Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    FrmLivOperRxSuperus.Show
End Sub


