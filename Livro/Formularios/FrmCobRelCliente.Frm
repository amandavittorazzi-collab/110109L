VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmCobRelCliente 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relação de Dados do Cadastro de  Clientes "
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
   Icon            =   "FrmCobRelCliente.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11475
      _Version        =   65536
      _ExtentX        =   20241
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
      Begin VB.Frame Frame3 
         Height          =   855
         Left            =   1830
         TabIndex        =   39
         Top             =   3120
         Width           =   2640
         Begin Threed.SSOption ChkCartao 
            Height          =   225
            Index           =   0
            Left            =   100
            TabIndex        =   7
            Top             =   150
            Width           =   2500
            _Version        =   65536
            _ExtentX        =   4410
            _ExtentY        =   397
            _StockProps     =   78
            Caption         =   "Entregue na Loja"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption ChkCartao 
            Height          =   225
            Index           =   1
            Left            =   100
            TabIndex        =   8
            Top             =   360
            Width           =   2500
            _Version        =   65536
            _ExtentX        =   4410
            _ExtentY        =   397
            _StockProps     =   78
            Caption         =   "Entregue na Residência"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption ChkCartao 
            Height          =   225
            Index           =   2
            Left            =   100
            TabIndex        =   9
            Top             =   570
            Width           =   2500
            _Version        =   65536
            _ExtentX        =   4410
            _ExtentY        =   397
            _StockProps     =   78
            Caption         =   "Geral"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
      End
      Begin VB.Frame Frame2 
         Height          =   855
         Left            =   90
         TabIndex        =   5
         Top             =   3120
         Width           =   1710
         Begin Threed.SSOption ChkAtivo 
            Height          =   225
            Index           =   0
            Left            =   100
            TabIndex        =   3
            Top             =   150
            Width           =   1200
            _Version        =   65536
            _ExtentX        =   2117
            _ExtentY        =   397
            _StockProps     =   78
            Caption         =   "Ativo"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
         End
         Begin Threed.SSOption ChkAtivo 
            Height          =   225
            Index           =   1
            Left            =   100
            TabIndex        =   37
            Top             =   360
            Width           =   1200
            _Version        =   65536
            _ExtentX        =   2117
            _ExtentY        =   397
            _StockProps     =   78
            Caption         =   "Inativo"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption ChkAtivo 
            Height          =   225
            Index           =   2
            Left            =   100
            TabIndex        =   38
            Top             =   570
            Width           =   1200
            _Version        =   65536
            _ExtentX        =   2117
            _ExtentY        =   397
            _StockProps     =   78
            Caption         =   "Geral"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
      End
      Begin VB.Frame Frame1 
         Height          =   900
         Left            =   90
         TabIndex        =   4
         Top             =   3960
         Width           =   4395
         Begin VB.TextBox TxtDtIni 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1000
            MaxLength       =   10
            TabIndex        =   14
            Top             =   520
            Width           =   1100
         End
         Begin VB.TextBox TxtDtFin 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3100
            MaxLength       =   10
            TabIndex        =   16
            Top             =   520
            Width           =   1100
         End
         Begin VB.TextBox TxtIni 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1000
            MaxLength       =   10
            TabIndex        =   10
            Top             =   200
            Width           =   1100
         End
         Begin VB.TextBox TxtFin 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3100
            MaxLength       =   10
            TabIndex        =   12
            Top             =   200
            Width           =   1100
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Inclusão :"
            Height          =   210
            Left            =   105
            TabIndex        =   13
            Top             =   520
            Width           =   690
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "a"
            Height          =   210
            Left            =   2600
            TabIndex        =   15
            Top             =   520
            Width           =   90
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Cartão :"
            Height          =   210
            Left            =   100
            TabIndex        =   6
            Top             =   200
            Width           =   570
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "a"
            Height          =   210
            Left            =   2600
            TabIndex        =   11
            Top             =   200
            Width           =   90
         End
      End
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "Iniciar Filtro"
         Height          =   600
         Left            =   100
         Picture         =   "FrmCobRelCliente.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   17
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4400
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   100
         Picture         =   "FrmCobRelCliente.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   35
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2700
         Picture         =   "FrmCobRelCliente.frx":0B9E
         Style           =   1  'Graphical
         TabIndex        =   36
         Top             =   5880
         Width           =   1800
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   2190
         Top             =   5910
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
      Begin Threed.SSFrame FraRelatorio 
         Height          =   2970
         Left            =   105
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   5239
         _StockProps     =   14
         Caption         =   "OPÇÕES DE RELATÓRIOS"
         ForeColor       =   128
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
         Font3D          =   1
         Begin VB.ListBox ListaRelatorio 
            BackColor       =   &H00E3FDFB&
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2535
            Left            =   150
            Sorted          =   -1  'True
            TabIndex        =   2
            Top             =   360
            Width           =   4035
         End
      End
      Begin Threed.SSFrame FraSelecao 
         Height          =   6135
         Left            =   4600
         TabIndex        =   18
         Top             =   180
         Width           =   6800
         _Version        =   65536
         _ExtentX        =   11994
         _ExtentY        =   10821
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
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   33
            Left            =   6400
            Picture         =   "FrmCobRelCliente.frx":0EA8
            Style           =   1  'Graphical
            TabIndex        =   33
            Top             =   2920
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   32
            Left            =   6075
            Picture         =   "FrmCobRelCliente.frx":1772
            Style           =   1  'Graphical
            TabIndex        =   32
            Top             =   2920
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   31
            Left            =   5750
            Picture         =   "FrmCobRelCliente.frx":203C
            Style           =   1  'Graphical
            TabIndex        =   31
            ToolTipText     =   "Classificar"
            Top             =   2920
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   2460
            Index           =   3
            Left            =   50
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   30
            Top             =   3250
            Width           =   6690
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   23
            Left            =   6400
            Picture         =   "FrmCobRelCliente.frx":2906
            Style           =   1  'Graphical
            TabIndex        =   28
            Top             =   1520
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   22
            Left            =   6075
            Picture         =   "FrmCobRelCliente.frx":31D0
            Style           =   1  'Graphical
            TabIndex        =   27
            Top             =   1520
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   21
            Left            =   5750
            Picture         =   "FrmCobRelCliente.frx":3A9A
            Style           =   1  'Graphical
            TabIndex        =   26
            ToolTipText     =   "Classificar"
            Top             =   1520
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   13
            Left            =   6400
            Picture         =   "FrmCobRelCliente.frx":4364
            Style           =   1  'Graphical
            TabIndex        =   23
            ToolTipText     =   "Filtrar"
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   12
            Left            =   6075
            Picture         =   "FrmCobRelCliente.frx":4C2E
            Style           =   1  'Graphical
            TabIndex        =   22
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   11
            Left            =   5750
            Picture         =   "FrmCobRelCliente.frx":54F8
            Style           =   1  'Graphical
            TabIndex        =   21
            ToolTipText     =   "Classificar"
            Top             =   150
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1020
            Index           =   2
            Left            =   50
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   25
            Top             =   1870
            Width           =   6690
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1020
            Index           =   1
            Left            =   50
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   20
            Top             =   480
            Width           =   6690
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(3)"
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
            Height          =   315
            Index           =   3
            Left            =   50
            TabIndex        =   29
            Top             =   2910
            Width           =   5600
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   0
            Left            =   6270
            Picture         =   "FrmCobRelCliente.frx":5DC2
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6510
            Picture         =   "FrmCobRelCliente.frx":668C
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(2)"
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
            Height          =   320
            Index           =   2
            Left            =   50
            TabIndex        =   24
            Top             =   1510
            Width           =   5600
         End
         Begin VB.Label LblLista 
            Alignment       =   2  'Center
            BackColor       =   &H80000002&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "LblLista(1)"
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
            Height          =   320
            Index           =   1
            Left            =   50
            TabIndex        =   19
            Top             =   140
            Width           =   5600
         End
         Begin VB.Label LblDisp 
            Alignment       =   2  'Center
            BackColor       =   &H00E3FDFB&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   50
            TabIndex        =   34
            Top             =   5800
            Width           =   6700
         End
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   255
         Left            =   100
         Top             =   4920
         Visible         =   0   'False
         Width           =   4400
         _ExtentX        =   7752
         _ExtentY        =   450
         ForeColor       =   -2147483639
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Picture         =   "FrmCobRelCliente.frx":6F56
         FillStyle       =   1
         Value           =   50
         FillAppearance  =   1
         CaptionStyle    =   1
      End
   End
End
Attribute VB_Name = "FrmCobRelCliente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
'*********************************************************************************************************************************
Dim SqlLdrBuf As Integer
Dim SqlLdrCpo As String
Dim SqlLdrCol As Integer
'*********************************************************************************************************************************
Dim ListaClass(6) As Boolean
Dim ListaClick As Boolean
Dim ListaItem(6) As Integer
Dim LstMax As Integer
Dim LstNom(6) As String
Dim LstTam(6) As Integer
Dim Titulo As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    TxtDtIni = "01/01/" + Format(TblWorkEmp("Data"), "YYYY")
    TxtDtFin = "31/12/" + Format(TblWorkEmp("Data"), "YYYY")
    '****************************************************************************************************************************
    TxtIni = "0000001"
    TxtFin = "9999999"
    '****************************************************************************************************************************
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    Relatorios
    '****************************************************************************************************************************
    Titulo = Me.Caption
    On Error Resume Next
    ListaRelatorio.ListIndex = 0
    '******************************PADROZINACAO**********************************************************************************
    LstMax = 0
    LstMax = LstMax + 1: LstNom(LstMax) = "Empresa":  LstTam(LstMax) = 2
    LstMax = LstMax + 1: LstNom(LstMax) = "Cidade": LstTam(LstMax) = 3
    LstMax = LstMax + 1: LstNom(LstMax) = "Tipo":  LstTam(LstMax) = 2
    '****************************************************************************************************************************
    For A = 1 To LstMax
        LblLista(A).Caption = UCase(" " + LstNom(A))
    Next A
    '****************************************************************************************************************************
    LimpaLista (0)
    '****************************************************************************************************************************
    CmdFiltro.SetFocus
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub Relatorios()
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    Tit = Left("Titulo" + Space(40), 40) + "NomedoRpt"
    If Not (ArquivExiste(Arq)) Then
        Open Arq For Output As #1
        Print #1, Tit
        Close #1
    End If
    Open Arq For Input As #1
    While Not (EOF(1))
        Line Input #1, WW
        WW = UCase(WW)
        If Len(WW) > 0 Then
            Nome = Trim(Left(WW, 40))
            Rpt = UCase(Trim(Mid(WW, 41)))
            Rpt = Replace(Rpt, UCase(".Rpt"), "")
            If (ArquivExiste(CaminhoRelatorio + Rpt + ".Rpt")) Then
                ListaRelatorio.AddItem (Left(UCase(Nome) + Space(40), 40) + UCase(Rpt))
            End If
        End If
    Wend
    Close #1
End Sub
Private Sub ListaRelatorio_Click()
    LblDisp = Trim(Left(ListaRelatorio.List(ListaRelatorio.ListIndex), 220))
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
'*********************************************************************************************************************************
Private Sub TxtDtIni_GotFocus()
    If TxtDtIni = "" Or Val(TxtDtIni) = 0 Then
        TxtDtIni = CStr(TblWorkEmp("Data"))
    End If
    TxtDtIni.SelStart = 0
    TxtDtIni.SelLength = Len(TxtDtIni)
    TxtDtIni.BackColor = &H80000016
End Sub
Private Sub TxtDtIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDtIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDtIni_LostFocus()
    TxtDtIni.BackColor = &H80000005
    If Len(TxtDtIni) <> 0 Then
        Set Foco = Me.TxtDtIni
        MascTip = "##/##/####": MascCpo = TxtDtIni: Mascara: TxtDtIni = MascRet
    End If
End Sub
Private Sub TxtDtFin_GotFocus()
    If TxtDtFin = "" Or Val(TxtDtFin) = 0 Then
        TxtDtFin = CStr(TblWorkEmp("Data"))
    End If
    TxtDtFin.SelStart = 0
    TxtDtFin.SelLength = Len(TxtDtFin)
    TxtDtFin.BackColor = &H80000016
End Sub
Private Sub TxtDtFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDtFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDtFin_LostFocus()
    TxtDtFin.BackColor = &H80000005
    If Len(TxtDtFin) <> 0 Then
        Set Foco = Me.TxtDtFin
        MascTip = "##/##/####": MascCpo = TxtDtFin: Mascara: TxtDtFin = MascRet
    End If
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub TxtIni_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtIni.SelStart = 0
    TxtIni.SelLength = Len(TxtIni)
    TxtIni.BackColor = &H80000016
End Sub
Private Sub TxtIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtIni = ""
        FocoPoint = True
        Set Foco = Me.TxtIni
        FrmGridCadCliente.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtIni_LostFocus()
    TxtIni.BackColor = &H80000005
    If TxtIni <> "" Then
        MascTip = "#######": MascCpo = TxtIni: Mascara: TxtIni = MascRet
        SQL = "SELECT Cartao FROM CadCliente "
        SQL = SQL + "WHERE CadCliente.Cartao = " + AspTip + TxtIni + AspTip
        SQLExecutar SQL
        Set TblCadCliente = Comando.Execute
        If TblCadCliente.EOF Then
            Set TblCadCliente = Nothing
            MsgBox "Não Cadastrado ...", vbInformation, "Atenção !!!"
            TxtIni.SetFocus
            Exit Sub
       End If
    End If
End Sub
Private Sub TxtFin_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtFin.SelStart = 0
    TxtFin.SelLength = Len(TxtFin)
    TxtFin.BackColor = &H80000016
End Sub
Private Sub TxtFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtFin = ""
        FocoPoint = True
        Set Foco = Me.TxtFin
        FrmGridCadCliente.Show
    End If
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtFin_LostFocus()
    TxtFin.BackColor = &H80000005
    If TxtFin <> "" Then
        MascTip = "#######": MascCpo = TxtFin: Mascara: TxtFin = MascRet
        SQL = "SELECT Cartao FROM CadCliente "
        SQL = SQL + "WHERE CadCliente.Cartao = " + AspTip + TxtFin + AspTip
        SQLExecutar SQL
        Set TblCadCliente = Comando.Execute
        If TblCadCliente.EOF Then
            Set TblCadCliente = Nothing
            MsgBox "Não Cadastrado ...", vbInformation, "Atenção !!!"
            TxtFin.SetFocus
            Exit Sub
       End If
    End If
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiltro_Click()
    If Not (ArquivExiste("D:\Programas_VB\Integrado\" + "Geral" + "\Menu\Menu.vbp")) Then
        If ListaRelatorio.ListIndex < 0 Then
            MsgBox "Selecione um Relatório ...", vbInformation, "Atenção !!!"
            ListaRelatorio.SetFocus
            Exit Sub
        End If
    End If
    '****************************************************************************************************************************
    LimpaLista (0)
    CarregaLista (1)
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Function LimpaLista(ByVal Index As Integer)
    For A = LstMax To 1 Step -1
        If Index = A Then Exit For
        Lista(A).Clear
        '************************************************************************************************************************
        CmdLista(A * 10 + 1).Enabled = False
        CmdLista(A * 10 + 2).Enabled = False
        CmdLista(A * 10 + 3).Enabled = False
        '************************************************************************************************************************
        CmdLista(A * 10 + 1).ToolTipText = "Classificar"
        CmdLista(A * 10 + 2).ToolTipText = "Todos"
        CmdLista(A * 10 + 3).ToolTipText = "Filtrar"
        '************************************************************************************************************************
        LblLista(A).BackColor = &H8000000F
    Next A
End Function
Private Sub Lista_DblClick(Index As Integer)
    LstIndex = Lista(Index).ListIndex
    If LstIndex < 0 Then Exit Sub
    LstTop = Lista(Index).TopIndex
    If Lista(Index).Selected(LstIndex) = True Then
        Lista(Index).Selected(LstIndex) = False
    Else
        Lista(Index).Selected(LstIndex) = True
    End If
    Lista(Index).TopIndex = LstTop
End Sub
Private Sub Lista_Click(Index As Integer)
    LstIndex = Lista(Index).ListIndex
    LblDisp = Trim(Left(Lista(Index).List(LstIndex), 220))
End Sub
Private Sub Lista_ItemCheck(Index As Integer, Item As Integer)
    If CmdLista(Index * 10 + 2).ToolTipText = "" Then Exit Sub
    Dim Ok As Boolean
    Ok = False
    ListaClick = True
    For A = 0 To Lista(Index).ListCount - 1
        If Lista(Index).Selected(A) = True Then
            Ok = True
            Exit For
        End If
    Next A
    If Ok = True Then
        CmdLista(Index * 10 + 2).Picture = ImgLista(1).Picture
    Else
        CmdLista(Index * 10 + 2).Picture = ImgLista(0).Picture
    End If
    If CmdLista(Index * 10 + 2).Picture = ImgLista(0).Picture Then
        CmdLista(Index * 10 + 2).ToolTipText = "Todos"
        CmdLista(Index * 10 + 3).Enabled = False
    Else
        CmdLista(Index * 10 + 2).ToolTipText = "Limpar"
        CmdLista(Index * 10 + 3).Enabled = True
    End If
End Sub
Private Sub CmdLista_Click(Indice As Integer)
    CmdIndex = Indice Mod 10
    Index = Indice \ 10
    LimpaLista (Index)
    If CmdIndex = 1 Then
        If ListaClass(Index) = False Then
            ListaClass(Index) = True
        Else
            ListaClass(Index) = False
        End If
        CarregaLista (Index)
        Exit Sub
    End If
    If CmdIndex = 2 Then
        Lista(Index).Visible = False
        DoEvents
        If InStr(UCase(CmdLista(Index * 10 + 2).ToolTipText), UCase("Todos")) <> 0 Then
            CmdLista(Index * 10 + 2).ToolTipText = ""
            For A = 0 To Lista(Index).ListCount - 1
                Lista(Index).Selected(A) = True
            Next A
            CmdLista(Index * 10 + 1).ToolTipText = ""
            Lista(Index).ListIndex = -1
            CmdLista(Index * 10 + 2).ToolTipText = "Limpar"
            CmdLista(Index * 10 + 2).Picture = ImgLista(1).Picture
            CmdLista(Index * 10 + 3).Enabled = True
        Else
            CmdLista(Index * 10 + 2).ToolTipText = ""
            For A = 0 To Lista(Index).ListCount - 1
                Lista(Index).Selected(A) = False
            Next A
            CmdLista(Index * 10 + 1).ToolTipText = ""
            Lista(Index).ListIndex = -1
            CmdLista(Index * 10 + 2).Picture = ImgLista(0).Picture
            CmdLista(Index * 10 + 2).ToolTipText = "Todos"
            CmdLista(Index * 10 + 3).Enabled = False
        End If
        Lista(Index).Visible = True
        DoEvents
        Exit Sub
    End If
    If CmdIndex = 3 Then
        Dim Itens As Integer
        Itens = 0
        For A = 0 To Lista(Index).ListCount - 1
            If Lista(Index).Selected(A) = True Then
                Itens = Itens + 1
            End If
        Next A
        ListaItem(Index) = Itens
        '************************************************************************************************************************
        '************************************************************************************************************************
        CarregaLista (Index + 1)
    End If
End Sub
Function CarregaLista(ByVal Index As Integer)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = LstMax + 1 Then
        CmdImpOK.Enabled = True
        Exit Function
    End If
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LimpaLista (Index - 1)
    LblLista(Index).BackColor = &H80000002
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 1 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " CadEmpresa.Codigo AS Codigo," + Chr(13)
        SQL = SQL + " CadEmpresa.Fantasia AS Nome" + Chr(13)
        SQL = SQL + " FROM CadCliente,CadEmpresa" + Chr(13)
        SQL = SQL + " WHERE CadCliente.Cartao BETWEEN " + MSqlStr(TxtIni) + " AND " + MSqlStr(TxtFin) + Chr(13)
        SQL = SQL + " AND   CadCliente.Inclusao BETWEEN " + MSqlDat(TxtDtIni) + " AND " + MSqlDat(TxtDtFin) + Chr(13)
        SQL = SQL + " AND   CadCliente.Loja = CadEmpresa.Codigo" + Chr(13)
        If ChkAtivo(0).Value = True Then
            SQL = SQL + " AND   CadCliente.CartaoAtivo IS NOT NULL" + Chr(13)
        End If
        If ChkAtivo(1).Value = True Then
            SQL = SQL + " AND   CadCliente.CartaoAtivo IS NULL" + Chr(13)
        End If
        If ChkCartao(0).Value = True Then
            SQL = SQL + " AND   CadCliente.CartaoCom = " + MSqlStr("L") + Chr(13)
        End If
        If ChkCartao(1).Value = True Then
            SQL = SQL + " AND   CadCliente.CartaoCom = " + MSqlStr("C") + Chr(13)
        End If
        SQL = SQL + " GROUP BY CadEmpresa.Codigo,CadEmpresa.Fantasia" + Chr(13)
        SQL = SQL + " ORDER BY CadEmpresa.Codigo,CadEmpresa.Fantasia"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(220), 220) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            MsgBox "NÃO há Codigo para este filtro...", vbInformation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " SUBSTR(Cep.Codigo,1,3) AS Codigo," + Chr(13)
        SQL = SQL + " Cep.Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM CadCliente , Cep " + Chr(13)
        SQL = SQL + " WHERE CadCliente.Cartao BETWEEN " + MSqlStr(TxtIni) + " AND " + MSqlStr(TxtFin) + Chr(13)
        SQL = SQL + " AND   CadCliente.Inclusao BETWEEN " + MSqlDat(TxtDtIni) + " AND " + MSqlDat(TxtDtFin) + Chr(13)
        SQL = SQL + " AND   CadCliente.Cep = Cep.Codigo" + Chr(13)
        If ChkAtivo(0).Value = True Then
            SQL = SQL + " AND   CadCliente.CartaoAtivo IS NOT NULL" + Chr(13)
        End If
        If ChkAtivo(1).Value = True Then
            SQL = SQL + " AND   CadCliente.CartaoAtivo IS NULL" + Chr(13)
        End If
        If ChkCartao(0).Value = True Then
            SQL = SQL + " AND   CadCliente.CartaoCom = " + MSqlStr("L") + Chr(13)
        End If
        If ChkCartao(1).Value = True Then
            SQL = SQL + " AND   CadCliente.CartaoCom = " + MSqlStr("C") + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "CadCliente.Loja") + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " SUBSTR(Cep.Codigo,1,3),Cep.Nome"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(Trim(TblCons("Codigo")) + "-" + TblCons("Nome") + Space(220), 220) + Trim(TblCons("Codigo")))
                Else
                    Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + Trim(TblCons("Codigo")) + Space(220), 220) + Trim(TblCons("Codigo")))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            MsgBox "NÃO há Codigo para este filtro...", vbInformation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    If Index = 3 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " CadClienteTipo.Codigo," + Chr(13)
        SQL = SQL + " CadClienteTipo.Limite" + Chr(13)
        SQL = SQL + " FROM" + Chr(13)
        SQL = SQL + " CadCliente,CadClienteTipo" + Chr(13)
        SQL = SQL + " WHERE CadCliente.Cartao BETWEEN " + MSqlStr(TxtIni) + " AND " + MSqlStr(TxtFin) + Chr(13)
        SQL = SQL + " AND   CadCliente.Inclusao BETWEEN " + MSqlDat(TxtDtIni) + " AND " + MSqlDat(TxtDtFin) + Chr(13)
        SQL = SQL + " AND   CadCliente.Tipo = CadClienteTipo.Codigo" + Chr(13)
        If ChkAtivo(0).Value = True Then
            SQL = SQL + " AND   CadCliente.CartaoAtivo IS NOT NULL" + Chr(13)
        End If
        If ChkAtivo(1).Value = True Then
            SQL = SQL + " AND   CadCliente.CartaoAtivo IS NULL" + Chr(13)
        End If
        If ChkCartao(0).Value = True Then
            SQL = SQL + " AND   CadCliente.CartaoCom = " + MSqlStr("L") + Chr(13)
        End If
        If ChkCartao(1).Value = True Then
            SQL = SQL + " AND   CadCliente.CartaoCom = " + MSqlStr("C") + Chr(13)
        End If
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "CadCliente.Loja") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "SUBSTR(CadCliente.Cep,1,3)") + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " CadClienteTipo.Codigo," + Chr(13)
        SQL = SQL + " CadClienteTipo.Limite"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
                If ListaClass(Index) = False Then
                    Lista(Index).AddItem (Left(TblCons("Codigo") + " " + MFormat(TblCons("Limite"), "##########,##") + Space(220), 220) + TblCons("Codigo"))
                Else
                    Lista(Index).AddItem (Left(Trim(MFormat(TblCons("Limite"), "##########,##")) + " " + TblCons("Codigo") + Space(220), 220) + TblCons("Codigo"))
                End If
                TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            MsgBox "NÃO há Codigo para este filtro...", vbInformation, "Atenção !!!"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    CmdLista(Index * 10 + 1).Enabled = True
    CmdLista(Index * 10 + 2).Enabled = True
    '****************************************************************************************************************************
    Lista(Index).ListIndex = -1
    LblDisp = ""
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Function
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub CmdImpOK_Click()
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório ...", vbInformation, "Atenção !!!"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + UsuarioOracle + ".WorkEmpObs" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".WorkEmpObs" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2) ," + Chr(13)
    SQL = SQL + " DataBase      DATE        ," + Chr(13)
    SQL = SQL + " Observacao    VARCHAR2(20)," + Chr(13)
    SQL = SQL + " Filtro        VARCHAR2(2048)" + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '************************************************************************************************************************
    '************************************************************************************************************************
    SQL = " INSERT INTO " + UsuarioOracle + ".WorkEmpObs" + Chr(13)
    SQL = SQL + " (Empresa,DataBase,Observacao,Filtro)" + Chr(13)
    SQL = SQL + " VALUES ("
    SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
    SQL = SQL + " " + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)
    SQL = SQL + " " + MSqlStr("" + LstNom(1) + "") + "," + Chr(13)
    SQL = SQL + " " + MSqlStr(Left(PLstSel("T", Lista(1), 2, "R", True), 2048)) + ")"
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    '************************************************************************************************************************
    SQL = " INSERT INTO " + UsuarioOracle + ".WorkEmpObs" + Chr(13)
    SQL = SQL + " (Empresa,DataBase,Observacao,Filtro)" + Chr(13)
    SQL = SQL + " VALUES ("
    SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
    SQL = SQL + " " + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)
    SQL = SQL + " " + MSqlStr("" + LstNom(2) + "") + "," + Chr(13)
    SQL = SQL + " " + MSqlStr(Left(PLstSel("T", Lista(2), LstTam(2), "R", True), 2048)) + ")"
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    '************************************************************************************************************************
    SQL = " INSERT INTO " + UsuarioOracle + ".WorkEmpObs" + Chr(13)
    SQL = SQL + " (Empresa,DataBase,Observacao,Filtro)" + Chr(13)
    SQL = SQL + " VALUES ("
    SQL = SQL + " " + MSqlStr(TblWorkEmp("Empresa")) + "," + Chr(13)
    SQL = SQL + " " + MSqlDat(TblWorkEmp("Data")) + "," + Chr(13)
    SQL = SQL + " " + MSqlStr("" + LstNom(3) + "") + "," + Chr(13)
    SQL = SQL + " " + MSqlStr(Left(PLstSel("T", Lista(3), LstTam(3), "R", True), 2048)) + ")"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Selecionando Arquivos..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".CadClienteRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".CadClienteRel AS" + Chr(13)
    SQL = SQL + " SELECT * FROM CadCliente" + Chr(13)
    SQL = SQL + " WHERE CadCliente.Cartao BETWEEN " + MSqlStr(TxtIni) + " AND " + MSqlStr(TxtFin) + Chr(13)
    SQL = SQL + " AND   CadCliente.Inclusao BETWEEN " + MSqlDat(TxtDtIni) + " AND " + MSqlDat(TxtDtFin) + Chr(13)
    If ChkAtivo(0).Value = True Then
        SQL = SQL + " AND   CadCliente.CartaoAtivo IS NOT NULL" + Chr(13)
    End If
    If ChkAtivo(1).Value = True Then
        SQL = SQL + " AND   CadCliente.CartaoAtivo IS NULL" + Chr(13)
    End If
    If ChkCartao(0).Value = True Then
        SQL = SQL + " AND   CadCliente.CartaoCom = " + MSqlStr("L") + Chr(13)
    End If
    If ChkCartao(1).Value = True Then
        SQL = SQL + " AND   CadCliente.CartaoCom = " + MSqlStr("C") + Chr(13)
    End If
    SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "CadCliente.Loja") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "SUBSTR(CadCliente.Cep,1,3)") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "CadCliente.Tipo") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_Cartao ON " + UsuarioOracle + ".CadClienteRel (IX_Cartao) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    SQL = " CREATE INDEX IX_Loja ON " + UsuarioOracle + ".CadClienteRel (IX_Loja) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    SQL = " CREATE INDEX IX_Cep ON " + UsuarioOracle + ".CadClienteRel (IX_Cep) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio..."
    '****************************************************************************************************************************
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) + ".Rpt"
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption + Titulo
    '****************************************************************************************************************************
    Imprimir.Action = 1
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
