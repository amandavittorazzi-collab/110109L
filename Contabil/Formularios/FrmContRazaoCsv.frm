VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmContRazaoCsv 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Razões Contábeis"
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
   Icon            =   "FrmContRazaoCsv.frx":0000
   LinkTopic       =   "Form1"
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
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   120
         Picture         =   "FrmContRazaoCsv.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   27
         Top             =   5850
         Width           =   1800
      End
      Begin VB.TextBox TxtArquivo 
         Height          =   315
         Left            =   90
         TabIndex        =   23
         Top             =   4815
         Width           =   4395
      End
      Begin VB.TextBox TxtDataFin 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   2880
         MaxLength       =   10
         TabIndex        =   22
         Top             =   3990
         Width           =   1100
      End
      Begin VB.TextBox TxtDataIni 
         Alignment       =   2  'Center
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1410
         MaxLength       =   10
         TabIndex        =   21
         Top             =   3990
         Width           =   1100
      End
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "Iniciar Filtro"
         Height          =   600
         Left            =   100
         Picture         =   "FrmContRazaoCsv.frx":2B966
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4380
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2680
         Picture         =   "FrmContRazaoCsv.frx":2BEF0
         Style           =   1  'Graphical
         TabIndex        =   20
         Top             =   5870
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
         WindowShowGroupTree=   -1  'True
         WindowShowSearchBtn=   -1  'True
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin Threed.SSFrame FraSelecao 
         Height          =   6135
         Left            =   4600
         TabIndex        =   2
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
            Height          =   285
            Index           =   30
            Left            =   5430
            Picture         =   "FrmContRazaoCsv.frx":2C1FA
            Style           =   1  'Graphical
            TabIndex        =   15
            ToolTipText     =   "Filtrar"
            Top             =   1590
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   23
            Left            =   6400
            Picture         =   "FrmContRazaoCsv.frx":2C344
            Style           =   1  'Graphical
            TabIndex        =   12
            ToolTipText     =   "Filtrar"
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   22
            Left            =   6075
            Picture         =   "FrmContRazaoCsv.frx":2CC0E
            Style           =   1  'Graphical
            TabIndex        =   11
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   21
            Left            =   5750
            Picture         =   "FrmContRazaoCsv.frx":2D4D8
            Style           =   1  'Graphical
            TabIndex        =   10
            ToolTipText     =   "Classificar"
            Top             =   150
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1020
            Index           =   2
            Left            =   3400
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   9
            Top             =   480
            Width           =   3350
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   31
            Left            =   5750
            Picture         =   "FrmContRazaoCsv.frx":2DDA2
            Style           =   1  'Graphical
            TabIndex        =   16
            ToolTipText     =   "Classificar"
            Top             =   1550
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   32
            Left            =   6075
            Picture         =   "FrmContRazaoCsv.frx":2E66C
            Style           =   1  'Graphical
            TabIndex        =   17
            Top             =   1550
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   33
            Left            =   6400
            Picture         =   "FrmContRazaoCsv.frx":2EF36
            Style           =   1  'Graphical
            TabIndex        =   18
            Top             =   1550
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   11
            Left            =   2390
            Picture         =   "FrmContRazaoCsv.frx":2F800
            Style           =   1  'Graphical
            TabIndex        =   5
            ToolTipText     =   "Classificar"
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   12
            Left            =   2720
            Picture         =   "FrmContRazaoCsv.frx":300CA
            Style           =   1  'Graphical
            TabIndex        =   6
            Top             =   150
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   13
            Left            =   3050
            Picture         =   "FrmContRazaoCsv.frx":30994
            Style           =   1  'Graphical
            TabIndex        =   7
            ToolTipText     =   "Filtrar"
            Top             =   150
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   3900
            Index           =   3
            Left            =   50
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   14
            Top             =   1870
            Width           =   6700
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   1020
            Index           =   1
            Left            =   50
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   4
            Top             =   480
            Width           =   3350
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
            Left            =   3400
            TabIndex        =   8
            Top             =   140
            Width           =   2300
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   0
            Left            =   6270
            Picture         =   "FrmContRazaoCsv.frx":3125E
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6510
            Picture         =   "FrmContRazaoCsv.frx":31B28
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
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
            Height          =   320
            Index           =   3
            Left            =   50
            TabIndex        =   13
            Top             =   1540
            Width           =   5330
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
            TabIndex        =   3
            Top             =   140
            Width           =   2300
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
            TabIndex        =   19
            Top             =   5800
            Width           =   6700
         End
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   195
         Left            =   450
         Top             =   3390
         Visible         =   0   'False
         Width           =   3825
         _ExtentX        =   6747
         _ExtentY        =   344
         BackColor       =   0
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
         FillColor       =   49152
         Picture         =   "FrmContRazaoCsv.frx":323F2
         FillStyle       =   1
         BorderStyle     =   0
         Value           =   50
      End
      Begin VB.Image Image1 
         Height          =   3285
         Left            =   450
         Picture         =   "FrmContRazaoCsv.frx":3240E
         Stretch         =   -1  'True
         Top             =   150
         Width           =   3825
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Caminho e Nome do Arquivo :"
         Height          =   210
         Left            =   90
         TabIndex        =   26
         Top             =   4620
         Width           =   2130
      End
      Begin VB.Label LblDataA 
         AutoSize        =   -1  'True
         Caption         =   "A"
         Height          =   210
         Left            =   2610
         TabIndex        =   25
         Top             =   3990
         Width           =   120
      End
      Begin VB.Label LblData 
         AutoSize        =   -1  'True
         Caption         =   "&Periodo :"
         Height          =   210
         Left            =   630
         TabIndex        =   24
         Top             =   3990
         Width           =   630
      End
   End
End
Attribute VB_Name = "FrmContRazaoCsv"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
'****************************************************************************************************************************
Dim ListaItem(6) As Integer
Dim ListaClick As Boolean
Dim ListaClass(6) As Boolean
Dim LstNom(6) As String
Dim LstTam(6) As Integer
Dim LstMax As Integer
Dim LstClick As Boolean
Dim Titulo As String
Dim DatIni As Date
Dim DatFim As Date
'****************************************************************************************************************************
Private Sub Form_Load()
    '****************************************************************************************************************************
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
  '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '******************************PADROZINACAO**********************************************************************************
    LstMax = 0
    LstMax = LstMax + 1: LstNom(LstMax) = "CCusto":         LstTam(LstMax) = 5        '1
    LstMax = LstMax + 1: LstNom(LstMax) = "Lote":           LstTam(LstMax) = 6        '2
    LstMax = LstMax + 1: LstNom(LstMax) = "Classificacao":  LstTam(LstMax) = 13       '3
    '****************************************************************************************************************************
    For A = 1 To LstMax
        LblLista(A).Caption = UCase(" " + (LstNom(A)))
    Next A
    '****************************************************************************************************************************
    LblLista(1).Caption = UCase("C.Custo")
    LblLista(2).Caption = UCase("Lote")
    LblLista(3).Caption = UCase("Classificacao")
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    DatIni = MDataPri(TblWorkEmp("Data"))
    DatFim = MDataUlt(TblWorkEmp("Data"))
    TxtDataIni = DatIni
    TxtDataFin = DatFim
    '****************************************************************************************************************************
    TxtArquivo = UCase("C:\INTEGRADO\RAZ" + TblWorkEmp("Empresa") + Format(TblWorkEmp("Data"), "MMYY") + ".CSV")
    '****************************************************************************************************************************
    Me.Show
    '****************************************************************************************************************************
    Titulo = Me.Caption
    On Error Resume Next
    ListaRelatorio.ListIndex = 0
    '****************************************************************************************************************************
    LimpaLista (0)
    '****************************************************************************************************************************
    CmdFiltro.SetFocus
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
'*********************************************************************************************************************************
'************************************************** Filtrar **********************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiltro_Click()
    '****************************************************************************************************************************
    LimpaLista (0)
    CarregaLista (1)
   '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Function LimpaLista(ByVal Index As Integer)
    '*********************************************************************************************************************************
    For A = 3 To 1 Step -1
       If Index = A Then Exit For
       Lista(A).Clear
       '*********************************************************************************************************************************
       If A = 3 Then
          CmdLista(A * 10 + 0).Enabled = False
       End If
       '*********************************************************************************************************************************
       CmdLista(A * 10 + 1).Enabled = False
       CmdLista(A * 10 + 2).Enabled = False: CmdLista(A * 10 + 2).Picture = ImgLista(0).Picture
       CmdLista(A * 10 + 3).Enabled = False
       '*********************************************************************************************************************************
       CmdLista(A * 10 + 1).ToolTipText = "Classificar"
       CmdLista(A * 10 + 2).ToolTipText = "Todos"
       CmdLista(A * 10 + 3).ToolTipText = "Filtrar"
       '*********************************************************************************************************************************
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
    If LstClick = True Then Exit Sub
    LstIndex = Lista(Index).ListIndex
    LblDisp = Trim(Left(Lista(Index).List(LstIndex), 120))
    For A = Index + 1 To LstMax
        Lista(A).Clear
        LblLista(A).BackColor = &H8000000F
        CmdLista(A * 10 + 1).Enabled = False
        CmdLista(A * 10 + 2).Enabled = False
        CmdLista(A * 10 + 3).Enabled = False
    Next A
    CmdImpOK.Enabled = False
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
    If CmdIndex = 0 Then
        Palavra = UCase(InputBox("Digite palavra completa ou abreviada" + vbCrLf + "com virgula ou ponto e virgula em qualquer ordem ..." + vbCrLf + "Separar as palavras por virgula para" + vbCrLf + "(E) ou por ponto e virgula para (OU)" + vbCrLf + "Ex : [CANETA,PLASTICA;AZUL]" + vbCrLf + "ou   [AZUL;PLASTICA CANETA]" + vbCrLf + vbCrLf + vbCrLf + "LOCALIZAR NA LISTA", "ATENÇÃO ! ! !", "", MDIForm1.Width / 2 - 2900, MDIForm1.Height / 2 - 900))
        If Palavra = "" Then
          Exit Sub
        End If
        Dim ListaTmp(99999)   As String
        Dim ListaOkTmp(99999) As String
        Dim ListaTmpQtd       As Single
        Dim ListaOkTmpQtd     As Single
        Dim PalavraItem(10)   As String
        Dim PalavraOk(10)     As Boolean
        Dim PalavraOkk        As Boolean
        Dim PalavraQtd        As Integer
        Dim PalavraTmp        As String
        PalavraTmp = "": PalavraQtd = 0
        For A = 1 To Len(Palavra)
            If Mid(Palavra, A, 1) = "," Or Mid(Palavra, A, 1) = ";" Then
               PalavraQtd = PalavraQtd + 1
               PalavraItem(PalavraQtd) = PalavraTmp
               PalavraTmp = ""
            Else
               PalavraTmp = PalavraTmp + Mid(Palavra, A, 1)
            End If
        Next A
        PalavraQtd = PalavraQtd + 1
        PalavraItem(PalavraQtd) = PalavraTmp
        LstClick = True
        Lista(Index).Visible = False
        ListaTmpQtd = 0
        ListaOkTmpQtd = 0
        For A = 0 To Lista(Index).ListCount - 1
            For B = 1 To PalavraQtd
                PalavraOk(B) = False
            Next B
            For B = 1 To PalavraQtd
                If InStr(Lista(Index).List(A), PalavraItem(B)) <> 0 Then
                   PalavraOk(B) = True
                End If
            Next B
            If InStr(Palavra, ",") <> 0 Then
               PalavraOkk = True
               For B = 1 To PalavraQtd
                   If PalavraOk(B) = False Then
                      PalavraOkk = False
                      Exit For
                   End If
               Next B
            Else
               PalavraOkk = False
               For B = 1 To PalavraQtd
                   If PalavraOk(B) = True Then
                      PalavraOkk = True
                      Exit For
                   End If
               Next B
            End If
            If PalavraOkk = True Or Lista(Index).Selected(A) = True Then
               ListaOkTmpQtd = ListaOkTmpQtd + 1
               ListaOkTmp(ListaOkTmpQtd) = Lista(Index).List(A)
            Else
               ListaTmpQtd = ListaTmpQtd + 1
               ListaTmp(ListaTmpQtd) = Lista(Index).List(A)
            End If
        Next A
        Lista(Index).Clear
        For A = 1 To ListaOkTmpQtd
            Lista(Index).AddItem (ListaOkTmp(A))
        Next A
        For A = 0 To Lista(Index).ListCount - 1
            Lista(Index).Selected(A) = True
        Next A
        For A = 1 To ListaTmpQtd
            Lista(Index).AddItem (ListaTmp(A))
        Next A
        For A = 0 To Lista(Index).ListCount - 1
            If Lista(Index).Selected(A) = True Then
                Lista(Index).TopIndex = A
                Lista(Index).ListIndex = A
            End If
        Next A
        Lista(Index).Visible = True
        DoEvents
        LstClick = False
        Exit Sub
    End If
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
        LstClick = True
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
        LstClick = False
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
        If Index < LstMax Then Lista(Index + 1).SetFocus
    End If
End Sub
Function CarregaLista(ByVal Index As Integer)
    '*********************************************************************************************************************************
    '************************************************** SELECOES FEITAS **************************************************************
    '*********************************************************************************************************************************
    If Index = 4 Then
       CmdImpOK.Enabled = True
       Exit Function
    End If
    Screen.MousePointer = vbHourglass
    '******************************************************
    LimpaLista (Index - 1)
    LblLista(Index).BackColor = &H80000002
    '*********************************************************************************************************************************
    If Index = 1 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " Codigo AS Codigo," + Chr(13)
        SQL = SQL + " Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM CadCCusto" + Chr(13)
        SQL = SQL + " WHERE Codigo IN(" + Chr(13)
        SQL = SQL + "                  SELECT S.CCusto" + Chr(13)
        SQL = SQL + "                  FROM  ContLancamento P,ContLancamentoCCusto S" + Chr(13)
        SQL = SQL + "                  WHERE P.Registro = S.Registro" + Chr(13)
        SQL = SQL + "                  AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "                  AND   P.Data " + MSqlDatBt(DatIni, DatFim) + Chr(13)
        SQL = SQL + "                  GROUP BY S.CCusto" + Chr(13)
        SQL = SQL + "                 )"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        If Not (TblCons.EOF) Then
            TblCons.MoveFirst
            While Not (TblCons.EOF)
               If ListaClass(Index) = False Then
                  Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(120), 120) + TblCons("Codigo"))
               Else
                  Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(120), 120) + TblCons("Codigo"))
               End If
               TblCons.MoveNext
            Wend
        Else
            Screen.MousePointer = 0
            Me.Hide
            MsgBox "Não há registros para esta seleção", , "Atenção ! ! !"
            Me.Show: DoEvents
        End If
        Set TblCons = Nothing
    End If
    '*********************************************************************************************************************************
    If Index = 2 Then
        SQL = "SELECT " + Chr(13)
        SQL = SQL + " P.Lote AS Codigo," + Chr(13)
        SQL = SQL + " NVL(V.Nome,'SEM TIPO MOVIMENTO') AS Nome" + Chr(13)
        SQL = SQL + " FROM  ContLancamento P,ContLancamentoCCusto S,CadTipoMovimento V" + Chr(13)
        SQL = SQL + " WHERE P.Registro = S.Registro" + Chr(13)
        SQL = SQL + " AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   P.Data " + MSqlDatBt(DatIni, DatFim) + Chr(13)
        SQL = SQL + " AND   SUBSTR(P.Lote,4,3) = V.Codigo (+)" + Chr(13)
        SQL = SQL + " AND   P.TipoMovimento = V.Codigo (+)" + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "S.CCusto") + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " P.Lote," + Chr(13)
        SQL = SQL + " V.Nome"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TblCons.MoveFirst
        While Not (TblCons.EOF)
           If ListaClass(Index) = False Then
              Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(120), 120) + TblCons("Codigo"))
           Else
              Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(120), 120) + TblCons("Codigo"))
           End If
           TblCons.MoveNext
        Wend
        Set TblCons = Nothing
    End If
    '*********************************************************************************************************************************
    If Index = 3 Then
        SQL = " SELECT " + Chr(13)
        SQL = SQL + " V.Classificacao AS Codigo," + Chr(13)
        SQL = SQL + " V.Descricao AS Nome" + Chr(13)
        SQL = SQL + " FROM  ContLancamento P,ContLancamentoCCusto S,ContPlano V" + Chr(13)
        SQL = SQL + " WHERE P.Registro = S.Registro" + Chr(13)
        SQL = SQL + " AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   P.Data " + MSqlDatBt(DatIni, DatFim) + Chr(13)
        SQL = SQL + " AND   P.Empresa = V.Empresa" + Chr(13)
        SQL = SQL + " AND   P.Debite = V.Redutor" + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "S.CCusto") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "P.Lote") + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " V.Classificacao," + Chr(13)
        SQL = SQL + " V.Descricao" + Chr(13)
        SQL = SQL + " UNION" + Chr(13)
        SQL = SQL + " SELECT " + Chr(13)
        SQL = SQL + " V.Classificacao AS Codigo," + Chr(13)
        SQL = SQL + " V.Descricao AS Nome" + Chr(13)
        SQL = SQL + " FROM  ContLancamento P,ContLancamentoCCusto S,ContPlano V" + Chr(13)
        SQL = SQL + " WHERE P.Registro = S.Registro" + Chr(13)
        SQL = SQL + " AND   P.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   P.Data " + MSqlDatBt(DatIni, DatFim) + Chr(13)
        SQL = SQL + " AND   P.Empresa = V.Empresa" + Chr(13)
        SQL = SQL + " AND   P.Credite = V.Redutor" + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "S.CCusto") + Chr(13)
        SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "P.Lote") + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " V.Classificacao," + Chr(13)
        SQL = SQL + " V.Descricao" + Chr(13)
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        TblCons.MoveFirst
        While Not (TblCons.EOF)
           If MNull(TblCons("Codigo")) <> "" Then
                If ListaClass(Index) = False Then
                   Lista(Index).AddItem (Left(TblCons("Codigo") + "-" + TblCons("Nome") + Space(120), 120) + TblCons("Codigo"))
                Else
                   Lista(Index).AddItem (Left(Trim(TblCons("Nome")) + "-" + TblCons("Codigo") + Space(120), 120) + TblCons("Codigo"))
                End If
           End If
           TblCons.MoveNext
        Wend
        Set TblCons = Nothing
    End If
    '******************************************************
    If Index = 3 Then
        CmdLista(Index * 10 + 0).Enabled = True
    End If
    '******************************************************
    CmdLista(Index * 10 + 1).Enabled = True
    CmdLista(Index * 10 + 2).Enabled = True
    '******************************************************
    Lista(Index).ListIndex = -1
    LblDisp = ""
    '******************************************************
    Screen.MousePointer = 0
End Function
Private Sub CmdImpOK_Click()
    '****************************************************************************************************************************
    TxtArquivo = UCase(TxtArquivo)
    '****************************************************************************************************************************
    Me.Caption = "Limpando Tabela...": DoEvents
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContRazaoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContRazaoSdoDirRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando Lançamentos de Débitos ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContRazaoRel" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " AS  " + Chr(13)
    SQL = SQL + " SELECT  " + Chr(13)
    SQL = SQL + " L.Registro AS Registro ," + Chr(13)
    SQL = SQL + " '000000' AS Sequencia," + Chr(13)
    SQL = SQL + " L.Data AS Data ," + Chr(13)
    SQL = SQL + " L.Empresa AS Empresa ," + Chr(13)
    SQL = SQL + " L.Lote AS Lote ," + Chr(13)
    SQL = SQL + " (CASE" + Chr(13)
    SQL = SQL + "     WHEN" + Chr(13)
    SQL = SQL + "         INSTR(L.Historico,UPPER('Doc.N.')) <> 0" + Chr(13)
    SQL = SQL + "     THEN" + Chr(13)
    SQL = SQL + "         SUBSTR(L.Historico, INSTR(L.Historico, UPPER('Doc.N.')) + 6, 9)" + Chr(13)
    SQL = SQL + "     ELSE" + Chr(13)
    SQL = SQL + "         '         '" + Chr(13)
    SQL = SQL + "     END" + Chr(13)
    SQL = SQL + " ) AS Documento ," + Chr(13)
    SQL = SQL + " C.CCusto AS CCusto ," + Chr(13)
    SQL = SQL + " P.Classificacao  AS Analisado ," + Chr(13)
    SQL = SQL + " P.Classificacao  AS Classificacao ," + Chr(13)
    SQL = SQL + " P.Descricao AS Descricao ," + Chr(13)
    SQL = SQL + " X.Classificacao  AS Classificacaocpartida ," + Chr(13)
    SQL = SQL + " X.Descricao AS Descricaocpartida ," + Chr(13)
    SQL = SQL + " L.Historico AS Historico ," + Chr(13)
    SQL = SQL + " 0 AS VrAnterior ," + Chr(13)
    SQL = SQL + " 0 AS VrAnteriorCCusto ," + Chr(13)
    SQL = SQL + " C.Valor AS VrDebite ," + Chr(13)
    SQL = SQL + " 0 AS VrCredite ," + Chr(13)
    SQL = SQL + " 0 AS VrAtual ," + Chr(13)
    SQL = SQL + " 0 AS VrAtualCCusto" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + " ContLancamento L," + Chr(13)
    SQL = SQL + " ContLancamentoCCusto C," + Chr(13)
    SQL = SQL + " ContPlano P," + Chr(13)
    SQL = SQL + " ContPlano X" + Chr(13)
    SQL = SQL + " WHERE L.Empresa = C.Empresa" + Chr(13)
    SQL = SQL + " AND    L.Registro = C.Registro" + Chr(13)
    SQL = SQL + " AND    L.Empresa  = P.Empresa" + Chr(13)
    SQL = SQL + " AND    L.Debite   = P.Redutor" + Chr(13)
    SQL = SQL + " AND    L.Empresa  = X.Empresa" + Chr(13)
    SQL = SQL + " AND    L.Credite  = X.Redutor" + Chr(13)
    SQL = SQL + " AND    L.Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                  AND   L.Data " + MSqlDatBt(DatIni, DatFim) + Chr(13)
    SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "C.CCusto") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "L.Lote") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "P.Classificacao") + Chr(13)
    SQL = SQL + " AND    C.DC = " + MSqlStr("D") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando Lançamentos de Créditos ...": DoEvents
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContRazaoRel" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT  " + Chr(13)
    SQL = SQL + " L.Registro AS Registro ," + Chr(13)
    SQL = SQL + " '000000' AS Sequencia," + Chr(13)
    SQL = SQL + " L.Data AS Data ," + Chr(13)
    SQL = SQL + " L.Empresa AS Empresa ," + Chr(13)
    SQL = SQL + " L.Lote AS Lote ," + Chr(13)
    SQL = SQL + " (CASE" + Chr(13)
    SQL = SQL + "     WHEN" + Chr(13)
    SQL = SQL + "         INstr(L.Historico,Upper('Doc.N.')) <> 0" + Chr(13)
    SQL = SQL + "     THEN" + Chr(13)
    SQL = SQL + "         Substr(L.Historico, INstr(L.Historico, Upper('Doc.N.')) + 6, 9)" + Chr(13)
    SQL = SQL + "     ELSE" + Chr(13)
    SQL = SQL + "         '         '" + Chr(13)
    SQL = SQL + "     END" + Chr(13)
    SQL = SQL + " ) AS Documento ," + Chr(13)
    SQL = SQL + " C.CCusto AS CCusto ," + Chr(13)
    SQL = SQL + " X.Classificacao  AS Analisado ," + Chr(13)
    SQL = SQL + " P.Classificacao  AS Classificacao ," + Chr(13)
    SQL = SQL + " P.Descricao AS Descricao ," + Chr(13)
    SQL = SQL + " X.Classificacao  AS Classificacaocpartida ," + Chr(13)
    SQL = SQL + " X.Descricao AS Descricaocpartida ," + Chr(13)
    SQL = SQL + " L.Historico AS Historico ," + Chr(13)
    SQL = SQL + " 0 AS VrAnterior ," + Chr(13)
    SQL = SQL + " 0 AS VrAnteriorCCusto ," + Chr(13)
    SQL = SQL + " 0 AS VrCredite ," + Chr(13)
    SQL = SQL + " C.Valor AS VrDebite ," + Chr(13)
    SQL = SQL + " 0 AS VrAtual ," + Chr(13)
    SQL = SQL + " 0 AS VrAtualCCusto" + Chr(13)
    SQL = SQL + " FROM" + Chr(13)
    SQL = SQL + " ContLancamento L," + Chr(13)
    SQL = SQL + " ContLancamentoCCusto C," + Chr(13)
    SQL = SQL + " ContPlano P," + Chr(13)
    SQL = SQL + " ContPlano X" + Chr(13)
    SQL = SQL + " WHERE L.Empresa = C.Empresa" + Chr(13)
    SQL = SQL + " AND    L.Registro = C.Registro" + Chr(13)
    SQL = SQL + " AND    L.Empresa  = P.Empresa" + Chr(13)
    SQL = SQL + " AND    L.Credite  = P.Redutor" + Chr(13)
    SQL = SQL + " AND    L.Empresa  = X.Empresa" + Chr(13)
    SQL = SQL + " AND    L.Debite   = X.Redutor" + Chr(13)
    SQL = SQL + " AND    L.Empresa  = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "                  AND   L.Data " + MSqlDatBt(DatIni, DatFim) + Chr(13)
    SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "C.CCusto") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(2), LstTam(2), "R", True, "L.Lote") + Chr(13)
    SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "P.Classificacao") + Chr(13)
    SQL = SQL + " AND    C.DC = " + MSqlStr("C") + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContRazaoRel" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr("0000000000") + " AS Registro ," + Chr(13)
    SQL = SQL + " '000000' AS Sequencia," + Chr(13)
    SQL = SQL + MSqlDat(TblWorkEmp("Data")) + " AS Data ," + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa ," + Chr(13)
    SQL = SQL + MSqlStr(" ") + " AS Lote ," + Chr(13)
    SQL = SQL + MSqlStr(" ") + " AS Documento ," + Chr(13)
    SQL = SQL + MSqlStr("00000") + " AS CCusto ," + Chr(13)
    SQL = SQL + " Classificacao AS Analisado," + Chr(13)
    SQL = SQL + " Classificacao ," + Chr(13)
    SQL = SQL + " Descricao ," + Chr(13)
    SQL = SQL + MSqlStr(" ") + " AS ClassificacaoCPartida ," + Chr(13)
    SQL = SQL + MSqlStr(" ") + " AS DescricaoCPartida ," + Chr(13)
    SQL = SQL + MSqlStr(" ") + " AS Historico ," + Chr(13)
    SQL = SQL + " 0 AS VrAnterior ," + Chr(13)
    SQL = SQL + " 0 AS VrAnteriorCCusto ," + Chr(13)
    SQL = SQL + " 0 AS VrDebite ," + Chr(13)
    SQL = SQL + " 0 AS VrCredite ," + Chr(13)
    SQL = SQL + " 0 AS VrAtual ," + Chr(13)
    SQL = SQL + " 0 AS VrAtualCCusto " + Chr(13)
    SQL = SQL + " FROM ContPlano " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "Classificacao") + Chr(13)
    SQL = SQL + " AND   Classificacao NOT IN (SELECT Classificacao FROM  " + "T" + UsuarioCodigo + "_ContRazaoRel)" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContRazaoRel" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr("0000000000") + " AS Registro ," + Chr(13)
    SQL = SQL + " '000000' AS Sequencia," + Chr(13)
    SQL = SQL + MSqlDat(TblWorkEmp("Data")) + " AS Data ," + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " AS Empresa ," + Chr(13)
    SQL = SQL + MSqlStr(" ") + " AS Lote ," + Chr(13)
    SQL = SQL + MSqlStr(" ") + " AS Documento ," + Chr(13)
    SQL = SQL + MSqlStr("00000") + " AS CCusto ," + Chr(13)
    SQL = SQL + " Classificacao AS Analisado," + Chr(13)
    SQL = SQL + MSqlStr(" ") + " AS ClassificacaoCPartida ," + Chr(13)
    SQL = SQL + MSqlStr(" ") + " AS DescricaoCPartida ," + Chr(13)
    SQL = SQL + " Classificacao ," + Chr(13)
    SQL = SQL + " Descricao ," + Chr(13)
    SQL = SQL + MSqlStr(" ") + " AS Historico ," + Chr(13)
    SQL = SQL + " 0 AS VrAnterior ," + Chr(13)
    SQL = SQL + " 0 AS VrAnteriorCCusto ," + Chr(13)
    SQL = SQL + " 0 AS VrDebite ," + Chr(13)
    SQL = SQL + " 0 AS VrCredite ," + Chr(13)
    SQL = SQL + " 0 AS VrAtual ," + Chr(13)
    SQL = SQL + " 0 AS VrAtualCCusto " + Chr(13)
    SQL = SQL + " FROM ContPlano " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + PLstSel("A", Lista(3), LstTam(3), "R", True, "Classificacao") + Chr(13)
    SQL = SQL + " AND   Classificacao NOT IN (SELECT ClassificacaoCPartida FROM  " + "T" + UsuarioCodigo + "_ContRazaoRel)" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando Indice de Classificação ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_ContRazaoRel_Cla ON " + "T" + UsuarioCodigo + "_ContRazaoRel (Classificacao) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Movimentos de Classificação ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " AS  " + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " Classificacao ," + Chr(13)
    SQL = SQL + " 0 AS VrAnterior ," + Chr(13)
    SQL = SQL + " SUM(VrDebite) AS VrDebite ," + Chr(13)
    SQL = SQL + " SUM(VrCredite) AS VrCredite ," + Chr(13)
    SQL = SQL + " 0 AS VrAtual " + Chr(13)
    SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_ContRazaoRel" + Chr(13)
    SQL = SQL + " GROUP BY Classificacao " + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Gerando Indice da Totalização de Classificação ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_ContRazaoRelSdo.Cla ON " + "T" + UsuarioCodigo + "_ContRazaoRelSdo (Classificacao) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Ajustando Saldo Anterior da Totalização de Classificação ...": DoEvents
    '****************************************************************************************************************************
    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo SET " + Chr(13)
    SQL = SQL + " VrAnterior = (SELECT SUM(ContPlanoSaldoCC.SaldoInicial)" + Chr(13)
    SQL = SQL + "               FROM  ContPlanoSaldoCC" + Chr(13)
    SQL = SQL + "               WHERE ContPlanoSaldoCC.Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + "               AND   ContPlanoSaldoCC.Classificacao = " + "T" + UsuarioCodigo + "_ContRazaoRelSdo.Classificacao " + Chr(13)
    SQL = SQL + "               AND   ContPlanoSaldoCC.MesAno = " + MSqlStr(Format(DatIni, "MMYY")) + Chr(13)
    SQL = SQL + "               " + PLstSel("A", Lista(1), 5, "R", True, "ContPlanoSaldoCC.CCusto") + Chr(13)
    SQL = SQL + "              )" + Chr(13)
    SQL = SQL + " WHERE EXISTS (" + Chr(13)
    SQL = SQL + "               SELECT 1 " + Chr(13)
    SQL = SQL + "               FROM  ContPlanoSaldoCC" + Chr(13)
    SQL = SQL + "               WHERE ContPlanoSaldoCC.Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + "               AND   ContPlanoSaldoCC.Classificacao = " + "T" + UsuarioCodigo + "_ContRazaoRelSdo.Classificacao " + Chr(13)
    SQL = SQL + "               AND   ContPlanoSaldoCC.MesAno = " + MSqlStr(Format(TblWorkEmp("Data"), "MMYY")) + Chr(13)
    SQL = SQL + "               " + PLstSel("A", Lista(1), 5, "R", True, "ContPlanoSaldoCC.CCusto") + Chr(13)
    SQL = SQL + "              )" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Ajustando Saldo Atual da Totalização de Classificação ...": DoEvents
    '****************************************************************************************************************************
    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo SET " + Chr(13)
    SQL = SQL + " VrAnterior = 0" + Chr(13)
    SQL = SQL + " WHERE VrAnterior IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo SET " + Chr(13)
    SQL = SQL + " VrDebite = 0" + Chr(13)
    SQL = SQL + " WHERE VrDebite IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo SET " + Chr(13)
    SQL = SQL + " VrCredite = 0" + Chr(13)
    SQL = SQL + " WHERE VrCredite IS NULL"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo SET " + Chr(13)
    SQL = SQL + " VrAtual = VrAnterior - VrDebite + VrCredite "
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Excluindo Lançamentos Zerados ...": DoEvents
    '****************************************************************************************************************************
    SQL = "DELETE " + "T" + UsuarioCodigo + "_ContRazaoRel " + Chr(13)
    SQL = SQL + " WHERE Classificacao < " + MSqlStr("10000000000-0")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Excluindo Saldos Zerados ...": DoEvents
    '****************************************************************************************************************************
    SQL = "DELETE " + "T" + UsuarioCodigo + "_ContRazaoRelSdo " + Chr(13)
    SQL = SQL + " WHERE Classificacao < " + MSqlStr("10000000000-0")
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "SELECT ROWID, Classificacao , VrAnterior , VrDebite , VrCredite " + Chr(13)
    SQL = SQL + " FROM  " + "T" + UsuarioCodigo + "_ContRazaoRel" + Chr(13)
    SQL = SQL + " ORDER BY Classificacao , Data , Registro"
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        AC = ""
        Sequencia = 0
        While Not (TblCons.EOF)
            If TblCons("Classificacao") <> AC Then
                SQL = "SELECT SUM(SaldoInicial) AS SaldoInicial " + Chr(13)
                SQL = SQL + " FROM  ContPlanoSaldoCC" + Chr(13)
                SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
                SQL = SQL + " AND   MesAno = " + MSqlStr(Format(DatIni, "MMYY")) + Chr(13)
                SQL = SQL + " AND   Classificacao = " + MSqlStr(TblCons("Classificacao")) + Chr(13)
                SQL = SQL + " " + PLstSel("A", Lista(1), 5, "R", True, "CCusto") + Chr(13)
                Set TblConsSdo = AbreTabela.SqlSELECT(SQL)
                If Not (TblConsSdo.EOF) Then
                    SdoC = MVal(TblConsSdo("SaldoInicial"))
                Else
                    SdoC = 0
                End If
                Set TblConsSdo = Nothing
                AC = TblCons("Classificacao")
                '****************************************************************************************************************
                Me.Caption = "Ajustando Saldos Diarios : " + TblCons("Classificacao") + " ...": DoEvents
                '****************************************************************************************************************
            End If
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1: DoEvents
            '********************************************************************************************************************
            Sequencia = Sequencia + 1
            '********************************************************************************************************************
            SQL = "UPDATE " + "T" + UsuarioCodigo + "_ContRazaoRel SET" + Chr(13)
            SQL = SQL + " Sequencia = " + MSqlStr(PFormat(Sequencia, "######")) + " , " + Chr(13)
            SQL = SQL + " VrAnterior = " + MSqlNum(SdoC) + " , " + Chr(13)
            SdoC = SdoC - TblCons("VrDebite") + TblCons("VrCredite")
            SQL = SQL + " VrAtual = " + MSqlNum(SdoC) + Chr(13)
            SQL = SQL + " WHERE ROWID = " + MSqlStr(TblCons("ROWID"))
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            TblCons.MoveNext
        Wend
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    Me.Caption = "Criando Indice Data ...": DoEvents
    '****************************************************************************************************************************
    SQL = " CREATE INDEX IX_ContRazaoRel_Dat ON " + "T" + UsuarioCodigo + "_ContRazaoRel (Data) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
900
    '****************************************************************************************************************************
    Me.Caption = "Gerando Arquivo...": DoEvents
    '****************************************************************************************************************************
    On Error GoTo 1000
    Open TxtArquivo For Output As #1
    On Error GoTo 0
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + "  Sequencia," + Chr(13)
    SQL = SQL + "  Registro," + Chr(13)
    SQL = SQL + "  Data," + Chr(13)
    SQL = SQL + "  Empresa," + Chr(13)
    SQL = SQL + "  Lote," + Chr(13)
    SQL = SQL + "  Documento," + Chr(13)
    SQL = SQL + "  Analisado," + Chr(13)
    SQL = SQL + "  Classificacao," + Chr(13)
    SQL = SQL + "  Descricao," + Chr(13)
    SQL = SQL + "  ClassificacaoCPartida," + Chr(13)
    SQL = SQL + "  DescricaoCpartida," + Chr(13)
    SQL = SQL + "  Historico," + Chr(13)
    SQL = SQL + "  VrAnterior," + Chr(13)
    SQL = SQL + "  VrDebite," + Chr(13)
    SQL = SQL + "  VrCredite," + Chr(13)
    SQL = SQL + "  VrAtual" + Chr(13)
    SQL = SQL + "  FROM " + "T" + UsuarioCodigo + "_ContRazaoRel" + Chr(13)
    SQL = SQL + "  ORDER BY Sequencia" + Chr(13)
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Print #1, MChrStr(UCase("Sequencia")) + ";";
        Print #1, MChrStr(UCase("Registro")) + ";";
        Print #1, MChrStr(UCase("Data")) + ";";
        Print #1, MChrStr(UCase("Empresa")) + ";";
        Print #1, MChrStr(UCase("Lote")) + ";";
        Print #1, MChrStr(UCase("Debite")) + ";";
        Print #1, MChrStr(UCase("DescricaoDebite")) + ";";
        Print #1, MChrStr(UCase("Credite")) + ";";
        Print #1, MChrStr(UCase("DescricaoCredite")) + ";";
        Print #1, MChrStr(UCase("VrAnterior")) + ";";
        Print #1, MChrStr(UCase("VrDebite")) + ";";
        Print #1, MChrStr(UCase("VrCredite")) + ";";
        Print #1, MChrStr(UCase("VrAtual"))
        AC = TblCons("Analisado")
        While Not (TblCons.EOF)
            If AC <> TblCons("Analisado") Then
                AC = TblCons("Analisado")
                Print #1,
                Print #1,
                Print #1, MChrStr(UCase("Sequencia")) + ";";
                Print #1, MChrStr(UCase("Registro")) + ";";
                Print #1, MChrStr(UCase("Data")) + ";";
                Print #1, MChrStr(UCase("Empresa")) + ";";
                Print #1, MChrStr(UCase("Lote")) + ";";
                Print #1, MChrStr(UCase("Debite")) + ";";
                Print #1, MChrStr(UCase("DescricaoDebite")) + ";";
                Print #1, MChrStr(UCase("Credite")) + ";";
                Print #1, MChrStr(UCase("DescricaoCredite")) + ";";
                Print #1, MChrStr(UCase("VrAnterior")) + ";";
                Print #1, MChrStr(UCase("VrDebite")) + ";";
                Print #1, MChrStr(UCase("VrCredite")) + ";";
                Print #1, MChrStr(UCase("VrAtual"))
            End If
            Print #1, MSqlStr(TblCons("Sequencia")) + ";";
            Print #1, MSqlStr(TblCons("Registro")) + ";";
            Print #1, Format(TblCons("Data"), "DD/MM/YYYY") + ";";
            Print #1, MSqlStr(TblCons("Empresa")) + ";";
            Print #1, MSqlStr(TblCons("Lote")) + ";";
            Print #1, MChrStr(TblCons("Classificacao")) + ";";
            Print #1, MChrStr(TblCons("Descricao")) + ";";
            Print #1, MChrStr(TblCons("ClassificacaoCPartida")) + ";";
            Print #1, MChrStr(TblCons("DescricaoCpartida")) + ";";
            Print #1, PFormat(TblCons("VrAnterior"), "999999999999#,##") + ";";
            Print #1, PFormat(TblCons("VrDebite"), "999999999999#,##") + ";";
            Print #1, PFormat(TblCons("VrCredite"), "999999999999#,##") + ";";
            Print #1, PFormat(TblCons("VrAtual"), "999999999999#,##")
            TblCons.MoveNext
            Termometro.Value = Termometro.Value + 1
        Wend
    End If
    Set TblCons = Nothing
    Close
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    On Error GoTo 1000
    Open Replace(TxtArquivo, ".CSV", "_DIR.CSV") For Output As #1
    On Error GoTo 0
    '****************************************************************************************************************************
    SQL = " CREATE TABLE  " + "T" + UsuarioCodigo + "_ContRazaoSdoDirRel AS " + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " V.Empresa," + Chr(13)
    SQL = SQL + " V.Classificacao," + Chr(13)
    SQL = SQL + " V.Descricao," + Chr(13)
    SQL = SQL + " V.Data," + Chr(13)
    SQL = SQL + " ABS (S.VrAtual) AS SaldoFinal," + Chr(13)
    SQL = SQL + " CASE WHEN S.VrAtual<0 THEN 'D' ELSE 'C' END AS DC" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT" + Chr(13)
    SQL = SQL + "       Empresa," + Chr(13)
    SQL = SQL + "       Classificacao," + Chr(13)
    SQL = SQL + "       Descricao," + Chr(13)
    SQL = SQL + "       Data," + Chr(13)
    SQL = SQL + "       Max (Sequencia) AS Maximo" + Chr(13)
    SQL = SQL + "       FROM   ContRazaoRel" + Chr(13)
    SQL = SQL + "       GROUP BY" + Chr(13)
    SQL = SQL + "       Empresa," + Chr(13)
    SQL = SQL + "       Classificacao," + Chr(13)
    SQL = SQL + "       Descricao," + Chr(13)
    SQL = SQL + "       Data" + Chr(13)
    SQL = SQL + "      ) V," + Chr(13)
    SQL = SQL + "      ContRazaoRel S" + Chr(13)
    SQL = SQL + " WHERE V.Maximo = S.Sequencia" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " SELECT " + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " Classificacao," + Chr(13)
    SQL = SQL + " Descricao," + Chr(13)
    SQL = SQL + " Data," + Chr(13)
    SQL = SQL + " SaldoFinal," + Chr(13)
    SQL = SQL + " Dc" + Chr(13)
    SQL = SQL + " FROM " + "T" + UsuarioCodigo + "_ContRazaoSdoDirRel" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " Classificacao," + Chr(13)
    SQL = SQL + " Descricao," + Chr(13)
    SQL = SQL + " Data" + Chr(13)
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = PSqlCount(SQL)
    Termometro.Visible = True
    '****************************************************************************************************************************
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        Print #1, MChrStr(UCase("Empresa")) + ";";
        Print #1, MChrStr(UCase("Classificacao")) + ";";
        Print #1, MChrStr(UCase("Descricao")) + ";";
        Print #1, MChrStr(UCase("Data")) + ";";
        Print #1, MChrStr(UCase("SaldoFinal")) + ";";
        Print #1, MChrStr(UCase("DC"))
        AC = TblCons("Classificacao")
        While Not (TblCons.EOF)
            If AC <> TblCons("Classificacao") Then
                AC = TblCons("Classificacao")
                Print #1,
                Print #1,
                Print #1, MChrStr(UCase("Empresa")) + ";";
                Print #1, MChrStr(UCase("Classificacao")) + ";";
                Print #1, MChrStr(UCase("Descricao")) + ";";
                Print #1, MChrStr(UCase("Data")) + ";";
                Print #1, MChrStr(UCase("SaldoFinal")) + ";";
                Print #1, MChrStr(UCase("DC"))
            End If
            Print #1, MSqlStr(TblCons("Empresa")) + ";";
            Print #1, MChrStr(TblCons("Classificacao")) + ";";
            Print #1, MChrStr(TblCons("Descricao")) + ";";
            Print #1, Format(TblCons("Data"), "DD/MM/YYYY") + ";";
            Print #1, PFormat(TblCons("SaldoFinal"), "999999999999#,##") + ";";
            Print #1, MChrStr(TblCons("DC"))
            TblCons.MoveNext
            Termometro.Value = Termometro.Value + 1
        Wend
    End If
    Set TblCons = Nothing
    Close
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Me.Hide
    MsgBox "GERADOS (2) ARQUIVOS PARA ABRIR COM EXCEL" + Chr(13) + Chr(13) + TxtArquivo + Chr(13) + Replace(TxtArquivo, ".CSV", "_DIR.CSV") + Chr(13) + Chr(13) + "TABELA COM SALDO DIÁRIO" + Chr(13) + Chr(13) + "T" + UsuarioCodigo + "_CONTRAZAOSDODIRREL", , "Atenção ! ! !"
    Me.Show: DoEvents
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Exit Sub
1000
    MsgBox UCase("Arquivo " + TxtArquivo + Chr(13) + Chr(13) + "                   ABERTO NO EXCEL ..."), , "Atenção !!!"
    Resume 900
End Sub
Private Sub TxtArquivo_GotFocus()
    TxtArquivo.SelStart = 0
    TxtArquivo.SelLength = Len(TxtArquivo)
    TxtArquivo.BackColor = &H80000016
End Sub
Private Sub TxtArquivo_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
End Sub
Private Sub TxtArquivo_LostFocus()
    TxtArquivo.BackColor = &H80000005
    If Mid(TxtArquivo, 2, 2) <> ":\" Then TxtArquivo.SetFocus: Exit Sub
    If Right(TxtArquivo, 4) <> ".CSV" Then TxtArquivo.SetFocus: Exit Sub
End Sub
Private Sub TxtDataIni_GotFocus()
    TxtDataIni.SelStart = 0
    TxtDataIni.SelLength = Len(TxtDataIni)
    TxtDataIni.BackColor = &H80000016
End Sub
Private Sub TxtDataIni_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataIni_LostFocus()
    TxtDataIni.BackColor = &H80000005
    If TxtDataIni <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataIni: Mascara: TxtDataIni = MascRet
        '****************************************************************************************************************************
        DatIni = MDataPri(TxtDataIni)
        DatFim = MDataUlt(TxtDataFin)
        '****************************************************************************************************************************
        LimpaLista (0)
        '****************************************************************************************************************************
    End If
End Sub
Private Sub TxtDataFin_GotFocus()
    TxtDataFin.SelStart = 0
    TxtDataFin.SelLength = Len(TxtDataFin)
    TxtDataFin.BackColor = &H80000016
End Sub
Private Sub TxtDataFin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 3 Or KeyAscii = 8 Or KeyAscii = 22 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataFin_LostFocus()
    TxtDataFin.BackColor = &H80000005
    If TxtDataFin <> "" Then
        MascTip = "##/##/####": MascCpo = TxtDataFin: Mascara: TxtDataFin = MascRet
        '****************************************************************************************************************************
        DatIni = MDataPri(TxtDataIni)
        DatFim = MDataUlt(TxtDataFin)
        '****************************************************************************************************************************
        LimpaLista (0)
        '****************************************************************************************************************************
    End If
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
 Private Sub Form_Unload(Cancel As Integer)
    '****************************************************************************************************************************
End Sub

