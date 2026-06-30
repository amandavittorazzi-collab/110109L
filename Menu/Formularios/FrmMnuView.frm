VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmMnuView 
   Caption         =   "Cadastro de Materialized View"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   345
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
   Icon            =   "FrmMnuView.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin Threed.SSFrame SSFrame4 
      Height          =   6315
      Left            =   0
      TabIndex        =   0
      Top             =   30
      Width           =   11445
      _Version        =   65536
      _ExtentX        =   20188
      _ExtentY        =   11139
      _StockProps     =   14
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   19.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.CommandButton CmdOK 
         Caption         =   "&Ajustar"
         Height          =   900
         Left            =   810
         Picture         =   "FrmMnuView.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   5340
         Width           =   4000
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Cancelar"
         Height          =   900
         Left            =   6510
         Picture         =   "FrmMnuView.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   21
         Top             =   5340
         Width           =   4000
      End
      Begin VB.Frame Frame26 
         Height          =   4900
         Left            =   4740
         TabIndex        =   22
         Top             =   300
         Width           =   6585
         Begin VB.OptionButton OptBase 
            Caption         =   "24 Hr"
            Height          =   210
            Index           =   6
            Left            =   5760
            TabIndex        =   19
            Top             =   4600
            Value           =   -1  'True
            Width           =   705
         End
         Begin VB.OptionButton OptBase 
            Caption         =   "12 Hr"
            Height          =   210
            Index           =   5
            Left            =   4680
            TabIndex        =   18
            Top             =   4600
            Width           =   705
         End
         Begin VB.OptionButton OptBase 
            Caption         =   "6 Hr"
            Height          =   210
            Index           =   4
            Left            =   3800
            TabIndex        =   17
            Top             =   4600
            Width           =   615
         End
         Begin VB.OptionButton OptBase 
            Caption         =   "1 Hr"
            Height          =   210
            Index           =   3
            Left            =   2910
            TabIndex        =   16
            Top             =   4600
            Width           =   615
         End
         Begin VB.OptionButton OptBase 
            Caption         =   "30 min"
            Height          =   210
            Index           =   2
            Left            =   1980
            TabIndex        =   15
            Top             =   4600
            Width           =   885
         End
         Begin VB.OptionButton OptBase 
            Caption         =   "5 min"
            Height          =   210
            Index           =   1
            Left            =   1020
            TabIndex        =   14
            Top             =   4600
            Width           =   705
         End
         Begin VB.OptionButton OptBase 
            Caption         =   "Imediato"
            Height          =   210
            Index           =   0
            Left            =   30
            TabIndex        =   13
            Top             =   4600
            Width           =   915
         End
         Begin VB.TextBox TxtHora 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2520
            TabIndex        =   11
            Top             =   4260
            Width           =   1035
         End
         Begin VB.TextBox TxtInicio 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   750
            TabIndex        =   9
            Top             =   4290
            Width           =   1035
         End
         Begin VB.ListBox ListaView 
            BackColor       =   &H80000018&
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000FF&
            Height          =   2370
            Left            =   50
            Sorted          =   -1  'True
            TabIndex        =   5
            ToolTipText     =   "Click para Selecionar"
            Top             =   380
            Width           =   6500
         End
         Begin VB.ListBox ListaEmpresa 
            BackColor       =   &H80000018&
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00008000&
            Height          =   960
            Left            =   50
            Sorted          =   -1  'True
            TabIndex        =   7
            ToolTipText     =   "Duplo Click para Selecionar"
            Top             =   3270
            Width           =   6500
         End
         Begin VB.Label LblEmpresa 
            Alignment       =   2  'Center
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial Black"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   3690
            TabIndex        =   12
            Top             =   4260
            Width           =   2835
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Hora :"
            Height          =   195
            Left            =   1920
            TabIndex        =   10
            Top             =   4290
            Width           =   435
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Inicio :"
            Height          =   195
            Left            =   150
            TabIndex        =   8
            Top             =   4320
            Width           =   465
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "VIEWS EXISTENTES"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   195
            Left            =   50
            TabIndex        =   4
            Top             =   150
            Width           =   6500
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "FILIAIS"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   255
            Left            =   50
            TabIndex        =   6
            Top             =   2985
            Width           =   6500
         End
      End
      Begin Threed.SSFrame SSFrame1 
         Height          =   4900
         Left            =   120
         TabIndex        =   1
         Top             =   300
         Width           =   4605
         _Version        =   65536
         _ExtentX        =   8123
         _ExtentY        =   8643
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
         Begin VB.ListBox ListaTabela 
            BackColor       =   &H80000018&
            BeginProperty Font 
               Name            =   "Arial Narrow"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FF0000&
            Height          =   4335
            ItemData        =   "FrmMnuView.frx":149E
            Left            =   60
            List            =   "FrmMnuView.frx":14A5
            Sorted          =   -1  'True
            TabIndex        =   3
            ToolTipText     =   "Duplo Click para Ativar"
            Top             =   450
            Width           =   4500
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "TABELAS"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   255
            Left            =   50
            TabIndex        =   2
            Top             =   150
            Width           =   4500
         End
      End
   End
   Begin Crystal.CrystalReport Imprimir 
      Left            =   -60
      Top             =   810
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
   Begin MSComctlLib.ImageList ImlOpcoes 
      Left            =   -120
      Top             =   1560
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   8
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmMnuView.frx":14B6
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmMnuView.frx":17D2
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmMnuView.frx":1AEE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmMnuView.frx":1E0A
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmMnuView.frx":26E6
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmMnuView.frx":2A02
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmMnuView.frx":2E56
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FrmMnuView.frx":32AA
            Key             =   ""
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "FrmMnuView"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Lista As String
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    CarregaTabela
    CarregaView
    CarregaEmpresa
    If Usuariooracle <> ServicoOracle Then
        MsgBox "Somente usuário " + ServicoOracle + " poderá executal o módulo", vbCritical, "Atenção ! ! !"
        Unload Me
    End If
End Sub
Private Sub CarregaTabela()
    SQL = "SELECT TABLE_NAME AS Tabela " + Chr(13)
    SQL = SQL + " FROM ALL_TABLES " + Chr(13)
    SQL = SQL + " WHERE  " + Chr(13)
    SQL = SQL + " OWNER = " + AspTip + ServicoOracle + AspTip + Chr(13)
    SQL = SQL + " AND NOT (SUBSTR(TABLE_NAME,LENGTH(TABLE_NAME)-2,3) = " + AspTip + "TMP" + AspTip + Chr(13)
    SQL = SQL + "           OR" + Chr(13)
    SQL = SQL + "           SUBSTR(TABLE_NAME,LENGTH(TABLE_NAME)-2,3) = " + AspTip + "REL" + AspTip + Chr(13)
    SQL = SQL + "           OR" + Chr(13)
    SQL = SQL + "           LPAD(TABLE_NAME,4) = " + AspTip + "WORK" + AspTip + ")"
    SQL = SQL + " AND TABLE_NAME NOT IN  (SELECT Tabela FROM MnuView)"
    SQLExecutar (SQL)
    Set TblCons = Comando.Execute
    ListaTabela.Clear
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaTabela.AddItem (TblCons("Tabela"))
        TblCons.MoveNext
    Wend
    TblCons.MoveFirst
    Set TblCons = Nothing
End Sub
Private Sub CarregaView()
    SQL = "SELECT * FROM MnuView"
    SQLExecutar (SQL)
    Set TblCons = Comando.Execute
    ListaView.Clear
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaView.AddItem (Left(TblCons("Tabela") + Space(33), 33) + TblCons("Empresa") + " " + Format(TblCons("Inicio"), "DD/MM/YY") + " " + TblCons("Hora") + " " + UCase(OptBase(Val(TblCons("Frequencia"))).Caption))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
End Sub
Private Sub CarregaEmpresa()
    SQL = "SELECT * FROM CadEmpresa ORDER BY Codigo"
    SQLExecutar (SQL)
    Set TblCons = Comando.Execute
    TblCons.MoveFirst
    While Not (TblCons.EOF)
        ListaEmpresa.AddItem (TblCons("Codigo") + "-" + TblCons("Fantasia"))
        TblCons.MoveNext
    Wend
    Set TblCons = Nothing
End Sub
Private Sub ListaEmpresa_DblClick()
    LblEmpresa = ListaEmpresa
End Sub
Private Sub ListaTabela_DblClick()
    If LblEmpresa = "" Then
        MsgBox "Selecione Uma Empresa", vbInformation, "Atenção ! ! !"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    Lista = ListaTabela
    TxtInicio = Format(Date, "DD/MM/YYYY")
    TxtHora = Left(Time, 5)
    Msg = MsgBox(UCase("Deseja ATIVAR a View " + Lista) + " ???", vbQuestion + vbYesNo, "Atenção!")
    If Msg = vbYes Then
        SQL = "INSERT INTO MnuView (Tabela,Empresa, Inicio,Hora,Frequencia)"
        SQL = SQL + " VALUES ( "
        SQL = SQL + AspTip + Lista + AspTip + ","
        SQL = SQL + AspTip + Left(LblEmpresa, 2) + AspTip + ","
        MascTip = "##/##/####": MascCpo = Date: Mascara
        SQL = SQL + MascRetSql + ","
        SQL = SQL + AspTip + Left(Time, 5) + AspTip + ","
        SQL = SQL + AspTip + "6" + AspTip + ")"
        SQLExecutar (SQL)
        Comando.Execute
        CarregaTabela
        CarregaView
        '--------------------------------------------
        Open "C:\Linner\View.Bat" For Output As #1
        Print #1, "C:\oracle\ora92\bin\sqlplus.exe /nolog @C:\Linner\ViewSql.Sql"
        Close #1
        '--------------------------------------------
        Open "C:\Linner\ViewSql.Sql" For Output As #1
        If ServicoOracle = "SONATA" Then
            Print #1, "conn sonata/padrao@sonata;"
            Print #1, "create materialized view log on " + Lista + " with rowid;"
            Print #1, "create public synonym " + Lista + " for sonata." + Lista + ";"
            Print #1, "conn sonata/original@filial" + Left(LblEmpresa, 2) + ";"
            Print #1, "drop public synonym " + Lista + ";"
            Print #1, "drop materialized view sonata." + Lista + ";"
            Print #1, "drop table sonata." + Lista + ";"
            Print #1, "create materialized view sonata." + Lista + "  tablespace " + Chr(34) + "DADOS" + Chr(34) + " build immediate  refresh fast start with ";
            Print #1, "TO_DATE (" + AspTip + TxtInicio + " " + TxtHora + ":00" + AspTip + ",'DD/MM/RRRR HH24:MI:SS') next sysdate + ";
            If OptBase(0).Value = True Then Print #1, " 1440 / 1440 ";
            If OptBase(1).Value = True Then Print #1, " 5 / 1440 ";
            If OptBase(2).Value = True Then Print #1, " 30 / 1440 ";
            If OptBase(3).Value = True Then Print #1, " 60 / 1440 ";
            If OptBase(4).Value = True Then Print #1, " 360 / 1440 ";
            If OptBase(5).Value = True Then Print #1, " 720 /1440 ";
            If OptBase(6).Value = True Then Print #1, " 1440 / 1440 ";
            Print #1, "with rowid  AS  select * from " + Lista + "@SONATA;"
            Print #1, "create public synonym " + Lista + " for sonata." + Lista + ";"
            Print #1, "exec dbms_mview.refresh('" + Lista + "','F');"
            Print #1, "exit;"
            Close #1
            '--------------------------------------------
            Arq = "C:\Linner\View.Bat"
            Set Chamada = CreateObject("Wscript.Shell")
            Chamada.Run Arq, 1, 1
            Set Chamada = Nothing
        End If
    End If
End Sub
Private Sub ListaView_Click()
    Lista = ListaView
    For A = 0 To ListaEmpresa.ListCount - 1
        If Left(ListaEmpresa.List(A), 2) = Mid(Lista, 34, 2) Then
            ListaEmpresa.ListIndex = A
            LblEmpresa = ListaEmpresa.List(A)
            TxtInicio = Mid(Lista, 37, 6) + "20" + Mid(Lista, 43, 2)
            TxtHora = Mid(Lista, 46, 5)
        End If
    Next A
End Sub
Private Sub ListaView_DblClick()
    Exit Sub
    Lista = ListaView
    Tabela = Trim(Mid(Lista, 1, 33))
    Empresa = Mid(Lista, 34, 2)
    SQL = "DELETE MnuView WHERE "
    SQL = SQL + " Tabela LIKE (" + AspTip + "%" + Tabela + "%" + AspTip + ")"
    SQL = SQL + " AND "
    SQL = SQL + " Empresa = " + AspTip + Empresa + AspTip
    SQLExecutar (SQL)
    Comando.Execute
    CarregaTabela
    CarregaView
       '--------------------------------------------
        Open "C:\Linner\View.Bat" For Output As #1
        Print #1, "C:\oracle\ora92\bin\sqlplus.exe /nolog @C:\Linner\ViewSql.Sql"
        Close #1
        '--------------------------------------------
        Open "C:\Linner\ViewSql.Sql" For Output As #1
        If ServicoOracle = "SONATA" Then
            Print #1, "conn sonata/padrao@sonata;"
            Print #1, "drop materialized view  " + Lista + ";"
            Print #1, "conn sonata/original@filial" + Left(LblEmpresa, 2) + ";"
            Print #1, "drop public synonym " + Lista + ";"
            Print #1, "drop materialized view sonata." + Lista + ";"
            Print #1, "exit;"
            Close #1
            '--------------------------------------------
            Arq = "C:\Linner\View.Bat"
            Set Chamada = CreateObject("Wscript.Shell")
            Chamada.Run Arq, 1, 1
            Set Chamada = Nothing
       End If
End Sub
Private Sub CmdOk_Click()
        Open "C:\Linner\ViewSql.Sql" For Output As #1
        Tabela = Trim(Mid(Lista, 1, 33))
        Empresa = Mid(Lista, 34, 2)
        If ServicoOracle = "SONATA" Then
            Print #1, "conn sonata/padrao@sonata;"
            Print #1, "drop materialized view  log on " + Tabela + ";"
            Print #1, "create materialized view log on " + Tabela + " with rowid;"
            Print #1, "conn sonata/original@filial" + Left(LblEmpresa, 2) + ";"
            Print #1, "drop public synonym " + Tabela + ";"
            Print #1, "drop materialized view sonata." + Tabela + ";"
            Print #1, "drop table sonata." + Tabela + ";"
            Print #1, "create materialized view sonata." + Tabela + "  tablespace " + Chr(34) + "DADOS" + Chr(34) + " build immediate  refresh fast start with ";
            Print #1, "TO_DATE (" + AspTip + TxtInicio + " " + TxtHora + ":00" + AspTip + ",'DD/MM/RRRR HH24:MI:SS') next sysdate + ";
            If OptBase(0).Value = True Then Print #1, " 1440 / 1440 ";
            If OptBase(1).Value = True Then Print #1, " 5 / 1440 ";
            If OptBase(2).Value = True Then Print #1, " 30 / 1440 ";
            If OptBase(3).Value = True Then Print #1, " 60 / 1440 ";
            If OptBase(4).Value = True Then Print #1, " 360 / 1440 ";
            If OptBase(5).Value = True Then Print #1, " 720 /1440 ";
            If OptBase(6).Value = True Then Print #1, " 1440 / 1440 ";
            Print #1, "with rowid  AS  select * from " + Tabela + "@SONATA;"
            Print #1, "create public synonym " + Tabela + " for sonata." + Tabela + ";"
            Print #1, "exec dbms_mview.refresh('" + Tabela + "','F');"
            Print #1, "exit;"
            Close #1
            '--------------------------------------------
            Arq = "C:\Linner\View.Bat"
            Set Chamada = CreateObject("Wscript.Shell")
            Chamada.Run Arq, 1, 1
            Set Chamada = Nothing
        End If
        '--------------------------------------------
        SQL = "DELETE MnuView WHERE "
        SQL = SQL + " Tabela LIKE (" + AspTip + "%" + Tabela + "%" + AspTip + ")"
        SQL = SQL + " AND "
        SQL = SQL + " Empresa = " + AspTip + Empresa + AspTip
        SQLExecutar (SQL)
        Comando.Execute
        '--------------------------------------------
        SQL = "INSERT INTO MnuView (Tabela,Empresa, Inicio,Hora,Frequencia)"
        SQL = SQL + " VALUES ( "
        SQL = SQL + AspTip + Lista + AspTip + ","
        SQL = SQL + AspTip + Left(LblEmpresa, 2) + AspTip + ","
        MascTip = "##/##/####": MascCpo = TxtInicio: Mascara
        SQL = SQL + MascRetSql + ","
        SQL = SQL + AspTip + TxtHora + AspTip + ","
        If OptBase(0).Value = True Then SQL = SQL + AspTip + "6" + AspTip + ")"
        If OptBase(1).Value = True Then SQL = SQL + AspTip + "1" + AspTip + ")"
        If OptBase(2).Value = True Then SQL = SQL + AspTip + "2" + AspTip + ")"
        If OptBase(3).Value = True Then SQL = SQL + AspTip + "3" + AspTip + ")"
        If OptBase(4).Value = True Then SQL = SQL + AspTip + "4" + AspTip + ")"
        If OptBase(5).Value = True Then SQL = SQL + AspTip + "5" + AspTip + ")"
        If OptBase(6).Value = True Then SQL = SQL + AspTip + "6" + AspTip + ")"
        
        SQLExecutar (SQL)
        Comando.Execute
        CarregaTabela
        CarregaView
End Sub
Private Sub TxtInicio_GotFocus()
    TxtInicio.SelStart = 0
    TxtInicio.SelLength = Len(TxtInicio)
    TxtInicio.BackColor = &H80000016
End Sub
Private Sub TxtInicio_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtInicio_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtInicio_LostFocus()
    TxtInicio.BackColor = &H80000005
    If Len(TxtInicio) <> 0 Then
        Set Foco = Me.TxtInicio
        MascTip = "##/##/####": MascCpo = TxtInicio: Mascara: TxtInicio = MascRet
    End If
End Sub
Private Sub TxtHORA_GotFocus()
    TxtHora.SelStart = 0
    TxtHora.SelLength = Len(TxtHora)
    TxtHora.BackColor = &H80000016
End Sub
Private Sub TxtHORA_KeyDown(KeyCode As Integer, Shift As Integer)
   If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
   If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtHORA_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtHORA_LostFocus()
    TxtHora.BackColor = &H80000005
    If Len(TxtHora) <> 0 Then
        Set Foco = Me.TxtHora
        MascTip = "##:##": MascCpo = TxtHora: Mascara: TxtHora = MascRet
    End If
End Sub

Private Sub CmdCancel_Click()
    Unload Me
End Sub
