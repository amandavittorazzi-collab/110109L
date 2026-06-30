VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmRelLivPisCofinsIcms 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relatório Comparativo de Entradas e Saidas sem Incidência de Icms na Base"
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
   Icon            =   "FrmRelLivPisCofinsIcms.frx":0000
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
      Begin VB.CommandButton CmdFiltro 
         Caption         =   "Iniciar Filtro"
         Height          =   600
         Left            =   100
         Picture         =   "FrmRelLivPisCofinsIcms.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4400
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   120
         Picture         =   "FrmRelLivPisCofinsIcms.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   11
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2700
         Picture         =   "FrmRelLivPisCofinsIcms.frx":0B9E
         Style           =   1  'Graphical
         TabIndex        =   12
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
         Height          =   2700
         Left            =   105
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   4762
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
            Height          =   2205
            Left            =   150
            Sorted          =   -1  'True
            TabIndex        =   2
            Top             =   360
            Width           =   4035
         End
      End
      Begin Threed.SSFrame FraSelecao 
         Height          =   6135
         Left            =   4680
         TabIndex        =   4
         Top             =   180
         Width           =   6795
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
            Index           =   11
            Left            =   5760
            Picture         =   "FrmRelLivPisCofinsIcms.frx":0EA8
            Style           =   1  'Graphical
            TabIndex        =   7
            ToolTipText     =   "Classificar"
            Top             =   185
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   12
            Left            =   6090
            Picture         =   "FrmRelLivPisCofinsIcms.frx":1772
            Style           =   1  'Graphical
            TabIndex        =   8
            Top             =   185
            Width           =   320
         End
         Begin VB.CommandButton CmdLista 
            Height          =   320
            Index           =   13
            Left            =   6405
            Picture         =   "FrmRelLivPisCofinsIcms.frx":203C
            Style           =   1  'Graphical
            TabIndex        =   9
            ToolTipText     =   "Filtrar"
            Top             =   185
            Width           =   320
         End
         Begin VB.ListBox Lista 
            BackColor       =   &H00E3FDFB&
            Height          =   5100
            Index           =   1
            Left            =   60
            Sorted          =   -1  'True
            Style           =   1  'Checkbox
            TabIndex        =   6
            Top             =   525
            Width           =   6690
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
            Height          =   315
            Index           =   1
            Left            =   60
            TabIndex        =   5
            Top             =   180
            Width           =   5595
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   0
            Left            =   6270
            Picture         =   "FrmRelLivPisCofinsIcms.frx":2906
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
         End
         Begin VB.Image ImgLista 
            Height          =   270
            Index           =   1
            Left            =   6510
            Picture         =   "FrmRelLivPisCofinsIcms.frx":31D0
            Stretch         =   -1  'True
            Top             =   5800
            Visible         =   0   'False
            Width           =   270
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
            Left            =   60
            TabIndex        =   10
            Top             =   5800
            Width           =   6700
         End
      End
      Begin Threed.SSFrame FraData 
         Height          =   525
         Left            =   90
         TabIndex        =   13
         Top             =   4140
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   926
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
         Begin VB.TextBox TxtDataMax 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2790
            MaxLength       =   10
            TabIndex        =   15
            Top             =   150
            Width           =   1400
         End
         Begin VB.TextBox TxtDataMin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   870
            MaxLength       =   10
            TabIndex        =   14
            Top             =   150
            Width           =   1400
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2490
            TabIndex        =   17
            Top             =   180
            Width           =   120
         End
         Begin VB.Label LblData 
            AutoSize        =   -1  'True
            Caption         =   "Período :"
            Height          =   210
            Left            =   120
            TabIndex        =   16
            Top             =   180
            Width           =   630
         End
      End
      Begin Threed.SSFrame SSFrame1 
         Height          =   420
         Left            =   90
         TabIndex        =   18
         Top             =   3630
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   741
         _StockProps     =   14
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.CheckBox ChkTipo 
            Caption         =   "Pdv"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   225
            Index           =   2
            Left            =   3540
            TabIndex        =   21
            Top             =   150
            Width           =   800
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "VendaPedido"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   225
            Index           =   1
            Left            =   1740
            TabIndex        =   20
            Top             =   150
            Width           =   1400
         End
         Begin VB.CheckBox ChkTipo 
            Caption         =   "Gems"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00008000&
            Height          =   225
            Index           =   0
            Left            =   120
            TabIndex        =   19
            Top             =   150
            Value           =   1  'Checked
            Width           =   1400
         End
      End
   End
End
Attribute VB_Name = "FrmRelLivPisCofinsIcms"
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
'*********************************************************************************************************************************
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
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
    LstMax = LstMax + 1: LstNom(LstMax) = "Empresa":          LstTam(LstMax) = 2
    '****************************************************************************************************************************
    For A = 1 To LstMax
        LblLista(A).Caption = UCase(" " + LstNom(A))
    Next A
    '****************************************************************************************************************************
    LimpaLista (0)
    '****************************************************************************************************************************
    TxtDataMin = MDataPri(TblWorkEmp("Data"))
    TxtDataMax = TblWorkEmp("Data")
    '****************************************************************************************************************************
    TxtDataIni.SetFocus
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
'********************************************************************************************************************************
Private Sub Relatorios()
    ListaRelatorio.Clear
    '****************************************************************************************************************************
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    If Not (ArquivExiste(Arq)) Then Kill Arq
    Open Arq For Output As #1
    Print #1, Left("Titulo" + Space(40), 40) + "NomedoRpt"
    Print #1, Left("Analitico" + Space(40), 40) + "LivPisCofinsIcms.Rpt"
    Print #1, Left("Sintético" + Space(40), 40) + "LivPisCofinsIcmsSint.Rpt"
    Close #1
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
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub OptOk_Click(Index As Integer, Value As Integer)
    LimpaLista (0)
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub TxtDataMin_GotFocus()
    TxtDataMin.SelStart = 0
    TxtDataMin.SelLength = Len(TxtDataMin)
    TxtDataMin.BackColor = &H80000016
End Sub
Private Sub TxtDataMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataMin_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMin_LostFocus()
    TxtDataMin.BackColor = &H80000005
    If Len(TxtDataMin) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDataMin: Mascara: TxtDataMin = MascRet
        LimpaLista (0)
    End If
End Sub
Private Sub TxtDataMax_GotFocus()
    TxtDataMax.SelStart = 0
    TxtDataMax.SelLength = Len(TxtDataMax)
    TxtDataMax.BackColor = &H80000016
End Sub
Private Sub TxtDataMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataMax_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMax_LostFocus()
    TxtDataMax.BackColor = &H80000005
    If Len(TxtDataMax) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDataMax: Mascara: TxtDataMax = MascRet
        LimpaLista (0)
    End If
End Sub
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiltro_Click()
        If ListaRelatorio.ListIndex < 0 And Desenvolvimento = False Then
                MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção"
                ListaRelatorio.SetFocus
                Exit Sub
        End If
    '****************************************************************************************************************************
    LimpaLista (0)
    CarregaLista (1)
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
Function LimpaLista(ByVal Index As Integer)
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    For A = LstMax To 1 Step -1
        If Index = A Then Exit For
        Lista(A).Clear
        '************************************************************************************************************************
        CmdLista(A * 10 + 0).Enabled = False
        '************************************************************************************************************************
        CmdLista(A * 10 + 1).Enabled = False
        CmdLista(A * 10 + 2).Enabled = False: CmdLista(A * 10 + 2).Picture = ImgLista(0).Picture
        CmdLista(A * 10 + 3).Enabled = False
        '************************************************************************************************************************
        CmdLista(A * 10 + 0).ToolTipText = "Buscar"
        CmdLista(A * 10 + 1).ToolTipText = "Classificar"
        CmdLista(A * 10 + 2).ToolTipText = "Todos"
        CmdLista(A * 10 + 3).ToolTipText = "Filtrar"
        '************************************************************************************************************************
        LblLista(A).BackColor = &H8000000F
    Next A
    CmdImpOK.Enabled = False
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
    Dim ALoop As Integer
    '****************************************************************************************************************************
    LstIndex = Lista(Index).ListIndex
    LblDisp = Trim(Left(Lista(Index).List(LstIndex), 220))
    LimpaLista (Index)
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    For ALoop = Index + 1 To LstMax
        Lista(ALoop).Clear
        LblLista(ALoop).BackColor = &H8000000F
        CmdLista(ALoop * 10 + 0).Enabled = False
        CmdLista(ALoop * 10 + 1).Enabled = False
        CmdLista(ALoop * 10 + 2).Enabled = False
        CmdLista(ALoop * 10 + 3).Enabled = False
    Next ALoop
    '****************************************************************************************************************************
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
        Palavra = UCase(InputBox("Digite palavra completa ou abreviada" + vbCrLf + "com virgula ou ponto e virgula em qualquer ordem ..." + vbCrLf + "Separar AS palavras por virgula para" + vbCrLf + "(E) ou por ponto e virgula para (OU)" + vbCrLf + "Ex : [CANETA,PLASTICA;AZUL]" + vbCrLf + "ou   [AZUL;PLASTICA CANETA]" + vbCrLf + vbCrLf + vbCrLf + "LOCALIZAR NA LISTA", "ATENÇÃO ! ! !", "", MDIForm1.Width / 2 - 2900, MDIForm1.Height / 2 - 900))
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
        For ALoop = 1 To Len(Palavra)
            If Mid(Palavra, ALoop, 1) = "," Or Mid(Palavra, ALoop, 1) = ";" Then
               PalavraQtd = PalavraQtd + 1
               PalavraItem(PalavraQtd) = PalavraTmp
               PalavraTmp = ""
            Else
               PalavraTmp = PalavraTmp + Mid(Palavra, ALoop, 1)
            End If
        Next ALoop
        PalavraQtd = PalavraQtd + 1
        PalavraItem(PalavraQtd) = PalavraTmp
        LstClick = True
        Lista(Index).Visible = False
        ListaTmpQtd = 0
        ListaOkTmpQtd = 0
        For ALoop = 0 To Lista(Index).ListCount - 1
            For B = 1 To PalavraQtd
                PalavraOk(B) = False
            Next B
            For B = 1 To PalavraQtd
                If InStr(Lista(Index).List(ALoop), PalavraItem(B)) <> 0 Then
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
            If PalavraOkk = True Or Lista(Index).Selected(ALoop) = True Then
               ListaOkTmpQtd = ListaOkTmpQtd + 1
               ListaOkTmp(ListaOkTmpQtd) = Lista(Index).List(ALoop)
            Else
               ListaTmpQtd = ListaTmpQtd + 1
               ListaTmp(ListaTmpQtd) = Lista(Index).List(ALoop)
            End If
        Next ALoop
        Lista(Index).Clear
        For ALoop = 1 To ListaOkTmpQtd
            Lista(Index).AddItem (ListaOkTmp(ALoop))
        Next ALoop
        For ALoop = 0 To Lista(Index).ListCount - 1
            Lista(Index).Selected(ALoop) = True
        Next ALoop
        For ALoop = 1 To ListaTmpQtd
            Lista(Index).AddItem (ListaTmp(ALoop))
        Next ALoop
        For ALoop = 0 To Lista(Index).ListCount - 1
            If Lista(Index).Selected(ALoop) = True Then
                Lista(Index).TopIndex = ALoop
                Lista(Index).ListIndex = ALoop
            End If
        Next ALoop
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
        Lista(Index).Visible = False
        DoEvents
        If InStr(UCase(CmdLista(Index * 10 + 2).ToolTipText), UCase("Todos")) <> 0 Then
            CmdLista(Index * 10 + 2).ToolTipText = ""
            For ALoop = 0 To Lista(Index).ListCount - 1
                Lista(Index).Selected(ALoop) = True
            Next ALoop
            CmdLista(Index * 10 + 1).ToolTipText = ""
            Lista(Index).ListIndex = -1
            CmdLista(Index * 10 + 2).ToolTipText = "Limpar"
            CmdLista(Index * 10 + 2).Picture = ImgLista(1).Picture
            CmdLista(Index * 10 + 3).Enabled = True
        Else
            CmdLista(Index * 10 + 2).ToolTipText = ""
            For ALoop = 0 To Lista(Index).ListCount - 1
                Lista(Index).Selected(ALoop) = False
            Next ALoop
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
        For ALoop = 0 To Lista(Index).ListCount - 1
            If Lista(Index).Selected(ALoop) = True Then
                Itens = Itens + 1
            End If
        Next ALoop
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
        SQL = SQL + " Codigo AS Codigo," + Chr(13)
        SQL = SQL + " Nome AS Nome" + Chr(13)
        SQL = SQL + " FROM  CadEmpresa" + Chr(13)
        SQL = SQL + " WHERE Codigo <> '00'" + Chr(13)
        SQL = SQL + " GROUP BY" + Chr(13)
        SQL = SQL + " Codigo,Nome" + Chr(13)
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
            MsgBox "Não há Codigo para este filtro...", vbExclamation, "Atenção"
            Exit Function
        End If
        Set TblCons = Nothing
    End If
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    On Error Resume Next
    '****************************************************************************************************************************
    CmdLista(Index * 10 + 0).Enabled = True
    '****************************************************************************************************************************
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
    If ListaRelatorio.ListIndex < 0 And Desenvolvimento = False Then
        MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Selecionando Arquivos..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_SpedPisCofinsIcmsRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_SpedPisCofinsIcmsRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa       VARCHAR2(2) ," + Chr(13)
    SQL = SQL + " Tipo          VARCHAR2(10) ," + Chr(13)
    SQL = SQL + " Data          DATE        ," + Chr(13)
    If Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) <> UCase("LivPisCofinsIcmsSint") Then
        SQL = SQL + " Registro    VARCHAR2(20)," + Chr(13)
        SQL = SQL + " Documento   VARCHAR2(20)," + Chr(13)
    End If
    SQL = SQL + " Total         NUMBER(16,4)," + Chr(13)
    SQL = SQL + " ValorIcms     NUMBER(16,4)," + Chr(13)
    SQL = SQL + " PisBase       NUMBER(16,4)," + Chr(13)
    SQL = SQL + " Pis           NUMBER(16,4)," + Chr(13)
    SQL = SQL + " CofinsBase    NUMBER(16,4)," + Chr(13)
    SQL = SQL + " Cofins        NUMBER(16,4)," + Chr(13)
    SQL = SQL + " DifBase       NUMBER(16,4)," + Chr(13)
    SQL = SQL + " DifPis        NUMBER(16,4)," + Chr(13)
    SQL = SQL + " DifCofins     NUMBER(16,4) " + Chr(13)
    SQL = SQL + " )"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_SpedPisCofinsIcmsRel" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " Tipo," + Chr(13)
    SQL = SQL + " Data," + Chr(13)
    If Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) <> UCase("LivPisCofinsIcmsSint") Then
        SQL = SQL + " Registro," + Chr(13)
        SQL = SQL + " Documento," + Chr(13)
    End If
    SQL = SQL + " SUM(Total) AS Total," + Chr(13)
    SQL = SQL + " SUM(ValorIcms) AS ValorIcms," + Chr(13)
    SQL = SQL + " SUM(PisBase) AS PisBase," + Chr(13)
    SQL = SQL + " SUM(Pis)  AS Pis," + Chr(13)
    SQL = SQL + " SUM(CofinsBase) AS CofinsBase," + Chr(13)
    SQL = SQL + " SUM(Cofins) AS Cofins," + Chr(13)
    SQL = SQL + " SUM(DifBase) AS DifBase," + Chr(13)
    SQL = SQL + " SUM(DifPis) AS DifPis," + Chr(13)
    SQL = SQL + " SUM(DifCofins) AS DifCofins" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    If ChkTipo(0).Value = 1 Then
        SQL = SQL + " SELECT G.Empresa," + Chr(13)
        SQL = SQL + " 'GEMS' AS Tipo," + Chr(13)
        SQL = SQL + " G.Registro," + Chr(13)
        SQL = SQL + " G.Data," + Chr(13)
        SQL = SQL + " G.Documento||'/'||G.DocumentoSerie AS Documento," + Chr(13)
        SQL = SQL + " I.Produto," + Chr(13)
        SQL = SQL + " I.Total AS Total," + Chr(13)
        SQL = SQL + " I.ValorIcms AS ValorIcms," + Chr(13)
        SQL = SQL + " I.PisBase AS PisBase," + Chr(13)
        SQL = SQL + " I.AliquotaPis," + Chr(13)
        SQL = SQL + " I.Pis AS Pis," + Chr(13)
        SQL = SQL + " I.CofinsBase AS CofinsBase," + Chr(13)
        SQL = SQL + " I.AliquotaCofins," + Chr(13)
        SQL = SQL + " I.Cofins AS Cofins," + Chr(13)
        SQL = SQL + " I.CstPis," + Chr(13)
        SQL = SQL + " CASE WHEN (I.ValorIcms  > 0 AND (I.Total - I.PisBase = (I.ValorIcms + I.ValorIcmsSt))) THEN (I.Total-I.PisBase-I.ValorIcmsSt) ELSE 0 END AS DifBase," + Chr(13)
        SQL = SQL + " CASE WHEN (I.ValorIcms  > 0 AND (I.Total - I.PisBase = (I.ValorIcms + I.ValorIcmsSt))) THEN ROUND ((Total-PisBase-I.ValorIcmsSt) *AliquotaPis/100,2) ELSE 0 END AS DifPis," + Chr(13)
        SQL = SQL + " CASE WHEN (I.ValorIcms  > 0 AND (I.Total - I.PisBase = (I.ValorIcms + I.ValorIcmsSt))) THEN ROUND ((Total-PisBase-I.ValorIcmsSt) *AliquotaCofins/100,2) ELSE 0 END AS DifCofins" + Chr(13)
        SQL = SQL + " FROM   EstGems G,EstGemsItem I" + Chr(13)
        SQL = SQL + " WHERE G.Registro = I.Registro" + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "G.Empresa") + Chr(13)
        SQL = SQL + " AND   G.TipoGems = '1'" + Chr(13)
        SQL = SQL + " AND   G.Data BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   I.AliquotaPis<>0" + Chr(13)
       'SQL = SQL + " AND   SUBSTR(I.Cst,2,2) NOT IN ('10','60','70')" + Chr(13)
    End If
    If ChkTipo(1).Value = 1 Then
        If ChkTipo(0).Value = 1 Then
           SQL = SQL + " UNION " + Chr(13)
        End If
        SQL = SQL + " SELECT V.Empresa," + Chr(13)
        SQL = SQL + " 'PEDIDO' AS Tipo," + Chr(13)
        SQL = SQL + " V.Registro," + Chr(13)
        SQL = SQL + " V.DataPedido AS Data," + Chr(13)
        SQL = SQL + " V.Nota||'/'||V.Serie AS Documento," + Chr(13)
        SQL = SQL + " I.Produto," + Chr(13)
        SQL = SQL + " I.Total," + Chr(13)
        SQL = SQL + " I.ValorIcms," + Chr(13)
        SQL = SQL + " I.PisBase," + Chr(13)
        SQL = SQL + " I.AliquotaPis," + Chr(13)
        SQL = SQL + " I.Pis," + Chr(13)
        SQL = SQL + " I.CofinsBase," + Chr(13)
        SQL = SQL + " I.AliquotaCofins," + Chr(13)
        SQL = SQL + " I.Cofins," + Chr(13)
        SQL = SQL + " I.CstPis," + Chr(13)
        SQL = SQL + " CASE WHEN (I.ValorIcms  > 0 AND (I.Total - I.PisBase = (I.ValorIcms + I.ValorIcms_St))) THEN (I.Total-I.PisBase-I.ValorIcms_St) ELSE 0 END AS DifBase," + Chr(13)
        SQL = SQL + " CASE WHEN (I.ValorIcms  > 0 AND (I.Total - I.PisBase = (I.ValorIcms + I.ValorIcms_St))) THEN ROUND ((Total-PisBase-I.ValorIcms_St) *AliquotaPis/100,2) ELSE 0 END AS DifPis," + Chr(13)
        SQL = SQL + " CASE WHEN (I.ValorIcms  > 0 AND (I.Total - I.PisBase = (I.ValorIcms + I.ValorIcms_St))) THEN ROUND ((Total-PisBase-I.ValorIcms_St) *AliquotaCofins/100,2) ELSE 0 END AS DifCofins" + Chr(13)
        SQL = SQL + " FROM   VendaPedido V,VendaPedidoItem I" + Chr(13)
        SQL = SQL + " WHERE V.Registro = I.Registro" + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "V.Empresa") + Chr(13)
        SQL = SQL + " AND   V.EntSai = 'S'" + Chr(13)
        SQL = SQL + " AND   V.DataPedido BETWEEN " + MSqlDat(TxtDataMin) + " AND " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   I.AliquotaPis<>0" + Chr(13)
       'SQL = SQL + " AND   SUBSTR(I.Cst,2,2) NOT IN ('10','60','70')" + Chr(13)
    End If
    If ChkTipo(2).Value = 1 Then
        If ChkTipo(0).Value = 1 Or ChkTipo(1).Value = 1 Then
           SQL = SQL + " UNION " + Chr(13)
        End If
        SQL = SQL + " SELECT V.Empresa," + Chr(13)
        SQL = SQL + " 'PDV' AS Tipo," + Chr(13)
        SQL = SQL + " V.Registro," + Chr(13)
        SQL = SQL + " V.Data," + Chr(13)
        SQL = SQL + " I.Cupom||'/'||V.Ecf AS Documento," + Chr(13)
        SQL = SQL + " I.Produto," + Chr(13)
        SQL = SQL + " I.Total," + Chr(13)
        SQL = SQL + " I.ValorIcms," + Chr(13)
        SQL = SQL + " I.PisBase," + Chr(13)
        SQL = SQL + " I.AliquotaPis," + Chr(13)
        SQL = SQL + " I.Pis," + Chr(13)
        SQL = SQL + " I.CofinsBase," + Chr(13)
        SQL = SQL + " I.AliquotaCofins," + Chr(13)
        SQL = SQL + " I.Cofins," + Chr(13)
        SQL = SQL + " I.CstPis," + Chr(13)
        SQL = SQL + " I.Total-I.PisBase AS DifBase," + Chr(13)
        SQL = SQL + " ROUND ((Total-PisBase) *AliquotaPis/100,2) AS DifPis," + Chr(13)
        SQL = SQL + " ROUND ((Total-PisBase) *AliquotaCofins/100,2)  AS DifCofins" + Chr(13)
        SQL = SQL + " FROM   VendaEcf V,VendaEcfCupomItem I" + Chr(13)
        SQL = SQL + " WHERE V.Registro = I.Registro" + Chr(13)
        SQL = SQL + PLstSel("A", Lista(1), LstTam(1), "R", True, "V.Empresa") + Chr(13)
        SQL = SQL + " AND   V.Data BETWEEN " + MSqlDat(TxtDataMin) + " AND   " + MSqlDat(TxtDataMax) + Chr(13)
        SQL = SQL + " AND   I.AliquotaPis<>0" + Chr(13)
       'SQL = SQL + " AND   SUBSTR(I.Cst,2,2) NOT IN ('10','60','70')" + Chr(13)
    End If
    SQL = SQL + " )" + Chr(13)
    SQL = SQL + " GROUP BY " + Chr(13)
    SQL = SQL + " Empresa," + Chr(13)
    SQL = SQL + " Tipo," + Chr(13)
    SQL = SQL + " Data " + Chr(13)
    If Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) <> UCase("LivPisCofinsIcmsSint") Then
        SQL = SQL + ",Registro," + Chr(13)
        SQL = SQL + " Documento" + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX SpedPisCofinsIcmsRel_Reg ON " + "T" + UsuarioCodigo + "_SpedPisCofinsIcmsRel (Registro) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX SpedPisCofinsIcmsRel_Tip ON " + "T" + UsuarioCodigo + "_SpedPisCofinsIcmsRel (Tipo) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX SpedPisCofinsIcmsRel_Dat ON " + "T" + UsuarioCodigo + "_SpedPisCofinsIcmsRel (Data) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX SpedPisCofinsIcmsRel_Emp ON " + "T" + UsuarioCodigo + "_SpedPisCofinsIcmsRel (Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio...": DoEvents
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    Rpt = Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41) + ".Rpt"
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivPisCofinsIcms.rpt") Then
        '************************************************************************************************************************
        Sql_LivPisCofinsIcms
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("LivPisCofinsIcmsSint.rpt") Then
        '************************************************************************************************************************
        Sql_LivPisCofinsIcmsSint
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    Imprimir.Action = 1
    '****************************************************************************************************************************
    Me.Caption = Titulo: DoEvents
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
End Sub
Private Sub Sql_LivPisCofinsIcms()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     SpedPisCofinsIcmsRel.Empresa," + Chr(13)
    SQL = SQL + "     SpedPisCofinsIcmsRel.Tipo," + Chr(13)
    SQL = SQL + "     SpedPisCofinsIcmsRel.Data," + Chr(13)
    SQL = SQL + "     SpedPisCofinsIcmsRel.Registro," + Chr(13)
    SQL = SQL + "     SpedPisCofinsIcmsRel.Documento," + Chr(13)
    SQL = SQL + "     SpedPisCofinsIcmsRel.Total," + Chr(13)
    SQL = SQL + "     SpedPisCofinsIcmsRel.ValorIcms," + Chr(13)
    SQL = SQL + "     SpedPisCofinsIcmsRel.PisBase," + Chr(13)
    SQL = SQL + "     SpedPisCofinsIcmsRel.Pis," + Chr(13)
    SQL = SQL + "     SpedPisCofinsIcmsRel.CofinsBase," + Chr(13)
    SQL = SQL + "     SpedPisCofinsIcmsRel.Cofins," + Chr(13)
    SQL = SQL + "     SpedPisCofinsIcmsRel.DIFBase," + Chr(13)
    SQL = SQL + "     SpedPisCofinsIcmsRel.DIFPis," + Chr(13)
    SQL = SQL + "     SpedPisCofinsIcmsRel.DIFCofins," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_SpedPisCofinsIcmsRel SpedPisCofinsIcmsRel," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".CadEmpresa CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE SpedPisCofinsIcmsRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   SpedPisCofinsIcmsRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     SpedPisCofinsIcmsRel.Empresa ASC," + Chr(13)
    SQL = SQL + "     SpedPisCofinsIcmsRel.Tipo ASC," + Chr(13)
    SQL = SQL + "     SpedPisCofinsIcmsRel.Data ASC" + Chr(13)
End Sub
Private Sub Sql_LivPisCofinsIcmsSint()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "  SpedPisCofinsIcmsRel.Empresa," + Chr(13)
    SQL = SQL + "  SpedPisCofinsIcmsRel.Tipo," + Chr(13)
    SQL = SQL + "  SpedPisCofinsIcmsRel.Data," + Chr(13)
    SQL = SQL + "  SpedPisCofinsIcmsRel.Total," + Chr(13)
    SQL = SQL + "  SpedPisCofinsIcmsRel.ValorIcms," + Chr(13)
    SQL = SQL + "  SpedPisCofinsIcmsRel.PisBase," + Chr(13)
    SQL = SQL + "  SpedPisCofinsIcmsRel.Pis," + Chr(13)
    SQL = SQL + "  SpedPisCofinsIcmsRel.CofinsBase," + Chr(13)
    SQL = SQL + "  SpedPisCofinsIcmsRel.Cofins," + Chr(13)
    SQL = SQL + "  SpedPisCofinsIcmsRel.DIFBase," + Chr(13)
    SQL = SQL + "  SpedPisCofinsIcmsRel.DIFPis," + Chr(13)
    SQL = SQL + "  SpedPisCofinsIcmsRel.DIFCofins," + Chr(13)
    SQL = SQL + "  WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "  CadEmpresa.Nome" + Chr(13)
    SQL = SQL + " FROM   " + UsuarioOracle + ".T" + UsuarioCodigo + "_SpedPisCofinsIcmsRel SpedPisCofinsIcmsRel," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "        " + UsuarioOracle + ".CadEmpresa CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE SpedPisCofinsIcmsRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   SpedPisCofinsIcmsRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     SpedPisCofinsIcmsRel.Empresa ASC," + Chr(13)
    SQL = SQL + "     SpedPisCofinsIcmsRel.Tipo ASC," + Chr(13)
    SQL = SQL + "     SpedPisCofinsIcmsRel.Data ASC" + Chr(13)
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub


