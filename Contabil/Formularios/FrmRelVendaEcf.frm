VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form FrmRelVendaEcf 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relação de Pedidos de Vendas de Ecf"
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
   Icon            =   "FrmRelVendaEcf.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame SSFrame1 
      Height          =   6375
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   11475
      _Version        =   65536
      _ExtentX        =   20241
      _ExtentY        =   11245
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
      Begin Threed.SSFrame SSFrame3 
         Height          =   3150
         Left            =   6030
         TabIndex        =   20
         Top             =   1400
         Width           =   4845
         _Version        =   65536
         _ExtentX        =   8546
         _ExtentY        =   5556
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
         Begin VB.TextBox TxtEcfMax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   3260
            MaxLength       =   3
            TabIndex        =   36
            Top             =   1400
            Width           =   1100
         End
         Begin VB.TextBox TxtEcfMin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1750
            MaxLength       =   3
            TabIndex        =   34
            Top             =   1400
            Width           =   1100
         End
         Begin VB.TextBox TxtUsuMin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1750
            MaxLength       =   30
            TabIndex        =   30
            Top             =   1110
            Width           =   1100
         End
         Begin VB.TextBox TxtUsuMax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   3260
            MaxLength       =   30
            TabIndex        =   32
            Top             =   1110
            Width           =   1100
         End
         Begin VB.TextBox TxtRegMax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   3260
            MaxLength       =   8
            TabIndex        =   24
            Top             =   510
            Width           =   1100
         End
         Begin VB.TextBox TxtRegMin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1750
            MaxLength       =   8
            TabIndex        =   22
            Top             =   510
            Width           =   1100
         End
         Begin VB.TextBox TxtDatMax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   3260
            MaxLength       =   10
            TabIndex        =   28
            Top             =   810
            Width           =   1100
         End
         Begin VB.TextBox TxtDatMin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1750
            MaxLength       =   10
            TabIndex        =   26
            Top             =   810
            Width           =   1100
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            Caption         =   "à"
            Height          =   195
            Left            =   3000
            TabIndex        =   35
            Top             =   1400
            Width           =   90
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            Caption         =   "ECF"
            Height          =   195
            Left            =   405
            TabIndex        =   33
            Top             =   1395
            Width           =   300
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            Caption         =   "Usuário :"
            Height          =   195
            Left            =   405
            TabIndex        =   29
            Top             =   1110
            Width           =   630
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            Caption         =   "à"
            Height          =   195
            Left            =   3000
            TabIndex        =   31
            Top             =   1110
            Width           =   90
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "à"
            Height          =   195
            Left            =   3000
            TabIndex        =   23
            Top             =   510
            Width           =   90
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Registro :"
            Height          =   195
            Left            =   405
            TabIndex        =   21
            Top             =   510
            Width           =   675
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "à"
            Height          =   195
            Left            =   3000
            TabIndex        =   27
            Top             =   810
            Width           =   90
         End
         Begin VB.Label LblProduto 
            AutoSize        =   -1  'True
            Caption         =   "Data :"
            Height          =   195
            Left            =   405
            TabIndex        =   25
            Top             =   810
            Width           =   435
         End
      End
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&OK"
         Height          =   400
         Left            =   3240
         TabIndex        =   37
         Top             =   5790
         Width           =   1860
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Cancelar"
         Height          =   400
         Left            =   6240
         TabIndex        =   38
         Top             =   5800
         Width           =   1740
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   5400
         Top             =   5800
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
         Height          =   3150
         Left            =   500
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   1400
         Width           =   4845
         _Version        =   65536
         _ExtentX        =   8546
         _ExtentY        =   5556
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
         Begin Threed.SSOption OptRel 
            Height          =   255
            Index           =   2
            Left            =   225
            TabIndex        =   3
            Top             =   705
            Width           =   2145
            _Version        =   65536
            _ExtentX        =   3792
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "OptRel"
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
         Begin Threed.SSOption OptRel 
            Height          =   255
            Index           =   1
            Left            =   225
            TabIndex        =   2
            Top             =   465
            Width           =   2145
            _Version        =   65536
            _ExtentX        =   3792
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "OptRel"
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
         Begin Threed.SSOption OptRel 
            Height          =   255
            Index           =   8
            Left            =   225
            TabIndex        =   9
            Top             =   2205
            Width           =   2145
            _Version        =   65536
            _ExtentX        =   3792
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "OptRel"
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
         Begin Threed.SSOption OptRel 
            Height          =   255
            Index           =   6
            Left            =   225
            TabIndex        =   7
            Top             =   1710
            Width           =   2145
            _Version        =   65536
            _ExtentX        =   3792
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "OptRel"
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
         Begin Threed.SSOption OptRel 
            Height          =   255
            Index           =   7
            Left            =   225
            TabIndex        =   8
            Top             =   1965
            Width           =   2145
            _Version        =   65536
            _ExtentX        =   3792
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "OptRel"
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
         Begin Threed.SSOption OptRel 
            Height          =   255
            Index           =   4
            Left            =   225
            TabIndex        =   5
            Top             =   1215
            Width           =   2145
            _Version        =   65536
            _ExtentX        =   3792
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "OptRel"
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
         Begin Threed.SSOption OptRel 
            Height          =   255
            Index           =   5
            Left            =   225
            TabIndex        =   6
            Top             =   1455
            Width           =   2145
            _Version        =   65536
            _ExtentX        =   3792
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "OptRel"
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
         Begin Threed.SSOption OptRel 
            Height          =   255
            Index           =   9
            Left            =   225
            TabIndex        =   10
            Top             =   2460
            Width           =   2145
            _Version        =   65536
            _ExtentX        =   3792
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "OptRel"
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
         Begin Threed.SSOption OptRel 
            Height          =   255
            Index           =   10
            Left            =   2535
            TabIndex        =   11
            Top             =   465
            Width           =   2145
            _Version        =   65536
            _ExtentX        =   3792
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "OptRel"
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
         Begin Threed.SSOption OptRel 
            Height          =   255
            Index           =   11
            Left            =   2535
            TabIndex        =   12
            Top             =   705
            Width           =   2145
            _Version        =   65536
            _ExtentX        =   3792
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "OptRel"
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
         Begin Threed.SSOption OptRel 
            Height          =   255
            Index           =   12
            Left            =   2535
            TabIndex        =   13
            Top             =   960
            Width           =   2145
            _Version        =   65536
            _ExtentX        =   3792
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "OptRel"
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
         Begin Threed.SSOption OptRel 
            Height          =   255
            Index           =   3
            Left            =   225
            TabIndex        =   4
            Top             =   960
            Width           =   2145
            _Version        =   65536
            _ExtentX        =   3792
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "OptRel"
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
         Begin Threed.SSOption OptRel 
            Height          =   255
            Index           =   13
            Left            =   2535
            TabIndex        =   14
            Top             =   1215
            Width           =   2145
            _Version        =   65536
            _ExtentX        =   3792
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "OptRel"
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
         Begin Threed.SSOption OptRel 
            Height          =   255
            Index           =   14
            Left            =   2535
            TabIndex        =   15
            Top             =   1455
            Width           =   2145
            _Version        =   65536
            _ExtentX        =   3792
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "OptRel"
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
         Begin Threed.SSOption OptRel 
            Height          =   255
            Index           =   15
            Left            =   2535
            TabIndex        =   16
            Top             =   1710
            Width           =   2145
            _Version        =   65536
            _ExtentX        =   3792
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "OptRel"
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
         Begin Threed.SSOption OptRel 
            Height          =   255
            Index           =   16
            Left            =   2535
            TabIndex        =   17
            Top             =   1965
            Width           =   2145
            _Version        =   65536
            _ExtentX        =   3792
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "OptRel"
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
         Begin Threed.SSOption OptRel 
            Height          =   255
            Index           =   17
            Left            =   2535
            TabIndex        =   18
            Top             =   2205
            Width           =   2145
            _Version        =   65536
            _ExtentX        =   3792
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "OptRel"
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
         Begin Threed.SSOption OptRel 
            Height          =   255
            Index           =   18
            Left            =   2535
            TabIndex        =   19
            Top             =   2460
            Width           =   2145
            _Version        =   65536
            _ExtentX        =   3792
            _ExtentY        =   450
            _StockProps     =   78
            Caption         =   "OptRel"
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
   End
End
Attribute VB_Name = "FrmRelVendaEcf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim RelTitulo(18) As String
Dim RelRpt(18) As String
Dim Titulo As String

Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Titulo = Me.Caption
    ServerOk = "OK"
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '--------------------------------------------------------------------
    Relatorios
    '--------------------------------------------------------------------
    TxtRegMin = "": TxtRegMax = ""
    TxtDatMin = "": TxtDatMax = ""
    TxtEcfMin = "": TxtEcfMax = ""
    TxtUsuMin = "": TxtUsuMax = ""
    '--------------------------------------------------------------------
    FiltroSelecao
    '--------------------------------------------------------------------
    Relatorios
    Me.Show
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + "RelVendaEcf.Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
Private Sub Relatorios()
    For AA = 1 To 18
        OptRel(AA).Visible = False
    Next AA
    '------------------------------------------------------------------------------------------
    A = 0
    Arq = CaminhoRelatorio + "RelVendaEcf.Txt"
    If Not (ArquivExiste(Arq)) Then
        Open Arq For Output As #1
        Print #1, "Titulo                      NomedoRpt"
        Close #1
    End If
    Open Arq For Input As #1
    On Error GoTo 1000
    While Not (EOF(1))
        Line Input #1, WW
        WW = UCase(WW)
        If Len(WW) > 0 Then
            Nome = Trim(Left(WW, InStr(WW, " "))): Rpt = Replace(Trim(Mid(WW, InStr(WW, " "))), UCase(".Rpt"), "")
            If (ArquivExiste(CaminhoRelatorio + Rpt + UCase(".Rpt"))) Then
                A = A + 1
                RelTitulo(A) = Nome
                RelRpt(A) = Rpt
            End If
        End If
   Wend
1000
   Close #1
   For AA = 1 To A
        OptRel(AA).Caption = RelTitulo(AA)
        OptRel(AA).Visible = True
   Next AA
End Sub
Private Sub OptRel_Click(Index As Integer, Value As Integer)
    Me.Caption = "Relatórios de Gems - " + RelTitulo(Index) + "    [" + RelRpt(Index) + ".Rpt]"
      Opcao = Index
End Sub


Private Sub TxtRegMin_GotFocus()
    TxtRegMin.SelStart = 0
    TxtRegMin.SelLength = Len(TxtRegMin)
    TxtRegMin.BackColor = &H80000016
End Sub
Private Sub TxtRegMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRegMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtRegMin_LostFocus()
    TxtRegMin.BackColor = &H80000005
    If TxtRegMin <> "" Then
        MascTip = "########": MascCpo = TxtRegMin: Mascara: TxtRegMin = TblWorkEmp("Empresa") + Mid(MascRet, 3)
    End If
End Sub
Private Sub TxtRegMax_GotFocus()
    TxtRegMax.SelStart = 0
    TxtRegMax.SelLength = Len(TxtRegMax)
    TxtRegMax.BackColor = &H80000016
End Sub
Private Sub TxtRegMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtRegMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtRegMax_LostFocus()
    TxtRegMax.BackColor = &H80000005
    If TxtRegMax <> "" Then
        MascTip = "########": MascCpo = TxtRegMax: Mascara: TxtRegMax = TblWorkEmp("Empresa") + Mid(MascRet, 3)
    End If
End Sub
Private Sub TxtDatMin_GotFocus()
    TxtDatMin.SelStart = 0
    TxtDatMin.SelLength = Len(TxtDatMin)
    TxtDatMin.BackColor = &H80000016
End Sub
Private Sub TxtDatMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDatMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDatMin_LostFocus()
    TxtDatMin.BackColor = &H80000005
    If TxtDatMin <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDatMin: Mascara: TxtDatMin = MascRet
    End If
End Sub
Private Sub TxtDatMax_GotFocus()
    TxtDatMax.SelStart = 0
    TxtDatMax.SelLength = Len(TxtDatMax)
    TxtDatMax.BackColor = &H80000016
End Sub
Private Sub TxtDatMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtDatMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDatMax_LostFocus()
    TxtDatMax.BackColor = &H80000005
    If TxtDatMax <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDatMax: Mascara: TxtDatMax = MascRet
    End If
End Sub
Private Sub TxtStaMin_GotFocus()
    TxtStaMin.SelStart = 0
    TxtStaMin.SelLength = Len(TxtDesMax)
    TxtStaMin.BackColor = &H80000016
End Sub
Private Sub TxtStaMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtStaMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtUsuMin_GotFocus()
    TxtUsuMin.SelStart = 0
    TxtUsuMin.SelLength = Len(TxtUsuMin)
    TxtUsuMin.BackColor = &H80000016
End Sub
Private Sub TxtUsuMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtUsuMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
End Sub
Private Sub TxtUsuMin_LostFocus()
    TxtUsuMin.BackColor = &H80000005
End Sub
Private Sub TxtUsuMax_GotFocus()
    TxtUsuMax.SelStart = 0
    TxtUsuMax.SelLength = Len(TxtUsuMax)
    TxtUsuMax.BackColor = &H80000016
End Sub
Private Sub TxtUsuMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtUsuMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
End Sub
Private Sub TxtUsuMax_LostFocus()
    TxtUsuMax.BackColor = &H80000005
End Sub
Private Sub TxtEcfMin_GotFocus()
    TxtEcfMin.SelStart = 0
    TxtEcfMin.SelLength = Len(TxtEcfMin)
    TxtEcfMin.BackColor = &H80000016
End Sub
Private Sub TxtEcfMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEcfMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
End Sub
Private Sub TxtEcfMin_LostFocus()
    TxtEcfMin.BackColor = &H80000005
End Sub
Private Sub TxtEcfMax_GotFocus()
    TxtEcfMax.SelStart = 0
    TxtEcfMax.SelLength = Len(TxtEcfMax)
    TxtEcfMax.BackColor = &H80000016
End Sub
Private Sub TxtEcfMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEcfMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdImpCancel_Click: Exit Sub
    KeyAscii = Asc(UCase(Chr(KeyAscii))): If KeyAscii = Asc("'") Then KeyAscii = 0: Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        SendKeys "{TAB}"
    End If
End Sub
Private Sub TxtEcfMax_LostFocus()
    TxtEcfMax.BackColor = &H80000005
End Sub
Private Sub FiltroZerar()
    '--------------------------------------------------------------------
    TxtRegMin = "": TxtRegMax = ""
    TxtDatMin = "": TxtDatMax = ""
    TxtUsuMin = "": TxtUsuMax = ""
    TxtEcfMin = "": TxtEcfMax = ""
    '--------------------------------------------------------------------
End Sub
Private Sub FiltroSelecao()
    On Error Resume Next
    SqlWhere = " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SqlWhere = "SqlWHERE = " And CANCELADOOK Is Null
    If TxtRegMin = "" And TxtRegMax = "" Then
        '--------------------------------------------------------------------
        SQL = "SELECT Min(Registro) AS Resultado FROM VendaEcf " + SqlWhere
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TxtRegMin = TblCons(0)
        Set TblCons = Nothing
        '--------------------------------------------------------------------
        SQL = "SELECT Max(Registro) AS Resultado FROM VendaEcf " + SqlWhere
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TxtRegMax = TblCons(0)
        Set TblCons = Nothing
        '--------------------------------------------------------------------
    End If
    If TxtDatMin = "" And TxtDatMax = "" Then
        '--------------------------------------------------------------------
        SQL = "SELECT Min(Data) AS Resultado FROM VendaEcf " + SqlWhere
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TxtDatMin = TblCons(0)
        Set TblCons = Nothing
        '--------------------------------------------------------------------
        SQL = "SELECT Max(Data) AS Resultado FROM VendaEcf " + SqlWhere
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TxtDatMax = TblCons(0)
        Set TblCons = Nothing
        '--------------------------------------------------------------------
    End If
   '-------------------------------------------
    If TxtUsuMin = "" And TxtUsuMax = "" Then
        '--------------------------------------------------------------------
        SQL = "SELECT Min(UsuarioCadastro) AS Resultado FROM VendaEcf " + SqlWhere
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TxtUsuMin = TblCons(0)
        Set TblCons = Nothing
        '--------------------------------------------------------------------
        SQL = "SELECT Max(UsuarioCadastro) AS Resultado FROM VendaEcf " + SqlWhere
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TxtUsuMax = TblCons(0)
        Set TblCons = Nothing
        '--------------------------------------------------------------------
    End If
    '-------------------------------------------
    If TxtEcfMin = "" And TxtEcfMax = "" Then
        '--------------------------------------------------------------------
        SQL = "SELECT Min(Ecf) AS Resultado FROM VendaEcf " + SqlWhere
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TxtEcfMin = TblCons(0)
        Set TblCons = Nothing
        '--------------------------------------------------------------------
        SQL = "SELECT Max(Ecf) AS Resultado FROM VendaEcf " + SqlWhere
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TxtEcfMax = TblCons(0)
        Set TblCons = Nothing
        '--------------------------------------------------------------------
    End If
    Screen.MousePointer = 0
End Sub
Private Sub CmdImpOK_Click()
    '*******************************************************'
    Screen.MousePointer = vbHourglass
    '*******************************************************'
    SQL = "DROP TABLE " + UsuarioOracle + ".VendaEcfRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".VendaEcfRel" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + "  /*+ APPEND */ " + Chr(13)
    SQL = SQL + " * " + Chr(13)
    SQL = SQL + " FROM  VendaEcf " + Chr(13)
    SQL = SQL + " WHERE Registro BETWEEN " + MSqlStr(TxtRegMin) + " AND " + MSqlStr(TxtRegMax) + Chr(13)
    SQL = SQL + " AND   Data BETWEEN " + MSqlDat(TxtDatMin) + " AND " + MSqlDat(TxtDatMax) + Chr(13)
    SQL = SQL + " AND   UsuarioCadastro BETWEEN " + MSqlStr(TxtUsuMin) + " AND " + MSqlStr(TxtUsuMax) + Chr(13)
    SQL = SQL + " AND   Ecf BETWEEN " + MSqlStr(TxtEcfMin) + " AND " + MSqlStr(TxtEcfMax) + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*******************************************************'
    For A = 1 To 18
        If OptRel(A).Value = True Then
            Titulo = OptRel(A).Caption: Imprimir.ReportFileName = CaminhoRelatorio + RelRpt(A) + UCase(".Rpt")
            Exit For
        End If
    Next A
    '*************************************************************************************
    Imprimir.WindowTitle = "Vendas ECF - " + Titulo
    '*************************************************************************************
    Imprimir.Action = 1
    Screen.MousePointer = 0
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub



