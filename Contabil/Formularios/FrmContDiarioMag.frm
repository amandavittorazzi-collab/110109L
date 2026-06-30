VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Begin VB.Form FrmContDiarioMag 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Arquivos Magnéticos - Diário"
   ClientHeight    =   6465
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
   Icon            =   "FrmContDiarioMag.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6465
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   30
      TabIndex        =   0
      Top             =   0
      Width           =   11355
      _Version        =   65536
      _ExtentX        =   20029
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
      Begin Threed.SSFrame FraDados 
         Height          =   5970
         Left            =   10680
         TabIndex        =   1
         Top             =   120
         Width           =   11265
         _Version        =   65536
         _ExtentX        =   19870
         _ExtentY        =   10530
         _StockProps     =   14
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin VB.CommandButton CmdFiltrar 
            Caption         =   "&Filtrar"
            Height          =   900
            Left            =   150
            Picture         =   "FrmContDiarioMag.frx":08CA
            Style           =   1  'Graphical
            TabIndex        =   19
            Top             =   4850
            Width           =   2700
         End
         Begin VB.CommandButton CmdTxt 
            Caption         =   "&Gerar Arquivo ContDiarioMag.Txt"
            Height          =   900
            Index           =   0
            Left            =   2910
            Picture         =   "FrmContDiarioMag.frx":1194
            Style           =   1  'Graphical
            TabIndex        =   20
            Top             =   4850
            Width           =   2700
         End
         Begin VB.CommandButton CmdTxt 
            Caption         =   "&Sair"
            Height          =   900
            Index           =   2
            Left            =   8430
            Picture         =   "FrmContDiarioMag.frx":1A5E
            Style           =   1  'Graphical
            TabIndex        =   22
            Top             =   4850
            Width           =   2700
         End
         Begin VB.CommandButton CmdTxt 
            Caption         =   "&Gerar Arquivo Diario.Txt"
            Height          =   900
            Index           =   1
            Left            =   5640
            Picture         =   "FrmContDiarioMag.frx":1D68
            Style           =   1  'Graphical
            TabIndex        =   21
            Top             =   4850
            Width           =   2700
         End
         Begin VB.Frame Frame1 
            Height          =   1575
            Left            =   300
            TabIndex        =   2
            Top             =   1320
            Width           =   5535
            Begin VB.TextBox TxtDataMin 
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
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   1100
               MaxLength       =   10
               TabIndex        =   8
               Top             =   500
               Width           =   1700
            End
            Begin VB.TextBox TxtDataMax 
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
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   3200
               MaxLength       =   10
               TabIndex        =   10
               Top             =   500
               Width           =   1700
            End
            Begin VB.TextBox TxtRegistroMin 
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
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   1100
               MaxLength       =   10
               TabIndex        =   4
               Top             =   200
               Width           =   1700
            End
            Begin VB.TextBox TxtRegistroMax 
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
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   3200
               MaxLength       =   10
               TabIndex        =   6
               Top             =   200
               Width           =   1700
            End
            Begin VB.TextBox TxtLoteMin 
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
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   1100
               MaxLength       =   6
               TabIndex        =   12
               Top             =   800
               Width           =   1700
            End
            Begin VB.TextBox TxtLoteMax 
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
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   3200
               MaxLength       =   6
               TabIndex        =   14
               Top             =   800
               Width           =   1700
            End
            Begin VB.TextBox TxtContaMin 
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
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   1100
               MaxLength       =   13
               TabIndex        =   16
               Top             =   1100
               Width           =   1700
            End
            Begin VB.TextBox TxtContaMax 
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
               ForeColor       =   &H00000000&
               Height          =   285
               Left            =   3200
               MaxLength       =   13
               TabIndex        =   18
               Top             =   1100
               Width           =   1700
            End
            Begin VB.Label Label18 
               AutoSize        =   -1  'True
               Caption         =   "Data :"
               Height          =   195
               Left            =   300
               TabIndex        =   7
               Top             =   500
               Width           =   435
            End
            Begin VB.Label Label17 
               AutoSize        =   -1  'True
               Caption         =   "à"
               Height          =   195
               Left            =   3000
               TabIndex        =   9
               Top             =   500
               Width           =   90
            End
            Begin VB.Label Label16 
               AutoSize        =   -1  'True
               Caption         =   "Registro :"
               Height          =   195
               Left            =   300
               TabIndex        =   3
               Top             =   195
               Width           =   675
            End
            Begin VB.Label Label15 
               AutoSize        =   -1  'True
               Caption         =   "à"
               Height          =   195
               Left            =   3000
               TabIndex        =   5
               Top             =   200
               Width           =   90
            End
            Begin VB.Label Label14 
               AutoSize        =   -1  'True
               Caption         =   "Lote :"
               Height          =   195
               Left            =   300
               TabIndex        =   11
               Top             =   795
               Width           =   405
            End
            Begin VB.Label Label13 
               AutoSize        =   -1  'True
               Caption         =   "à"
               Height          =   195
               Left            =   3000
               TabIndex        =   13
               Top             =   800
               Width           =   90
            End
            Begin VB.Label Label12 
               AutoSize        =   -1  'True
               Caption         =   "Classific:"
               Height          =   195
               Left            =   300
               TabIndex        =   15
               Top             =   1095
               Width           =   615
            End
            Begin VB.Label Label10 
               AutoSize        =   -1  'True
               Caption         =   "à"
               Height          =   195
               Left            =   3000
               TabIndex        =   17
               Top             =   1100
               Width           =   90
            End
         End
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   3600
            Left            =   7140
            Picture         =   "FrmContDiarioMag.frx":2632
            Stretch         =   -1  'True
            Top             =   630
            Width           =   3270
         End
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Cancelar"
         Height          =   900
         Left            =   6500
         Picture         =   "FrmContDiarioMag.frx":B0A0
         Style           =   1  'Graphical
         TabIndex        =   39
         Top             =   5200
         Width           =   4000
      End
      Begin VB.CommandButton CmdOK 
         Caption         =   "&OK"
         Height          =   900
         Left            =   800
         Picture         =   "FrmContDiarioMag.frx":B96A
         Style           =   1  'Graphical
         TabIndex        =   38
         Top             =   5200
         Width           =   4000
      End
      Begin Threed.SSFrame FraCod 
         Height          =   4950
         Left            =   270
         TabIndex        =   23
         Top             =   150
         Width           =   10005
         _Version        =   65536
         _ExtentX        =   17648
         _ExtentY        =   8731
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
         Begin VB.CommandButton CmdBusCam 
            Caption         =   "..."
            Height          =   255
            Left            =   9240
            TabIndex        =   43
            Top             =   1020
            Width           =   385
         End
         Begin VB.CheckBox ChkRegua 
            Caption         =   "Regua"
            Height          =   225
            Left            =   270
            TabIndex        =   42
            Top             =   4500
            Width           =   1605
         End
         Begin VBUProgressBarControl.VBUProgress Termometro 
            Height          =   255
            Left            =   270
            Top             =   4200
            Width           =   9510
            _ExtentX        =   16775
            _ExtentY        =   450
            BackColor       =   12648447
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
            FillColor       =   65280
            Picture         =   "FrmContDiarioMag.frx":C234
            FillStyle       =   1
            Value           =   50
            CaptionStyle    =   1
         End
         Begin VB.TextBox ListaDet 
            BeginProperty Font 
               Name            =   "Lucida Console"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   2745
            Left            =   270
            MultiLine       =   -1  'True
            ScrollBars      =   3  'Both
            TabIndex        =   41
            Text            =   "FrmContDiarioMag.frx":C250
            Top             =   1400
            Width           =   9555
         End
         Begin VB.TextBox TxtDestino 
            Height          =   345
            Left            =   2400
            TabIndex        =   31
            Top             =   1000
            Width           =   6645
         End
         Begin VB.CommandButton CmdLocalizar 
            Height          =   390
            Left            =   9420
            Picture         =   "FrmContDiarioMag.frx":C25B
            Style           =   1  'Graphical
            TabIndex        =   40
            ToolTipText     =   "Localizar"
            Top             =   200
            Width           =   465
         End
         Begin VB.TextBox TxtPagLivro 
            Alignment       =   1  'Right Justify
            Height          =   345
            Left            =   9090
            TabIndex        =   37
            Top             =   4500
            Width           =   705
         End
         Begin VB.TextBox TxtLinhasPag 
            Alignment       =   1  'Right Justify
            Height          =   345
            Left            =   6360
            TabIndex        =   35
            Top             =   4500
            Width           =   705
         End
         Begin VB.TextBox TxtColuna 
            Alignment       =   1  'Right Justify
            Height          =   345
            Left            =   3600
            TabIndex        =   33
            Top             =   4500
            Width           =   705
         End
         Begin VB.TextBox TxtFolha 
            Alignment       =   1  'Right Justify
            Height          =   345
            Left            =   8700
            TabIndex        =   29
            Top             =   600
            Width           =   705
         End
         Begin VB.TextBox TxtLivro 
            Alignment       =   1  'Right Justify
            Height          =   345
            Left            =   2400
            TabIndex        =   27
            Top             =   600
            Width           =   705
         End
         Begin VB.TextBox TxtArquivo 
            Height          =   345
            Left            =   2400
            TabIndex        =   25
            Top             =   200
            Width           =   7000
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "Caminho e Arquivo Destino  : "
            Height          =   210
            Left            =   240
            TabIndex        =   30
            Top             =   1000
            Width           =   2130
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Num. Página por Livro  : "
            Height          =   210
            Left            =   7260
            TabIndex        =   36
            Top             =   4500
            Width           =   1755
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Num.Linhas por Página  : "
            Height          =   210
            Left            =   4440
            TabIndex        =   34
            Top             =   4500
            Width           =   1830
         End
         Begin VB.Label Label4 
            AutoSize        =   -1  'True
            Caption         =   "Num.Colunas :"
            Height          =   210
            Left            =   2460
            TabIndex        =   32
            Top             =   4500
            Width           =   1035
         End
         Begin VB.Label Label3 
            AutoSize        =   -1  'True
            Caption         =   "Próxima Folha : "
            Height          =   210
            Left            =   7380
            TabIndex        =   28
            Top             =   600
            Width           =   1140
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            Caption         =   "Livro : "
            Height          =   210
            Left            =   300
            TabIndex        =   26
            Top             =   600
            Width           =   495
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Caminho e Arquivo Origem : "
            Height          =   210
            Left            =   270
            TabIndex        =   24
            Top             =   200
            Width           =   2055
         End
      End
      Begin MSComDlg.CommonDialog CdlAbrir 
         Left            =   4860
         Top             =   5520
         _ExtentX        =   847
         _ExtentY        =   847
         _Version        =   393216
         FontName        =   "Arial"
         FromPage        =   1
      End
      Begin Crystal.CrystalReport ImprimirTxt 
         Left            =   5610
         Top             =   5520
         _ExtentX        =   741
         _ExtentY        =   741
         _Version        =   348160
         Destination     =   2
         WindowBorderStyle=   0
         WindowControlBox=   -1  'True
         WindowMaxButton =   0   'False
         WindowMinButton =   0   'False
         PrintFileType   =   2
         PrintFileLinesPerPage=   60
         WindowShowSearchBtn=   -1  'True
         WindowShowPrintSetupBtn=   -1  'True
      End
   End
End
Attribute VB_Name = "FrmContDiarioMag"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    TxtLivro = "1"
    TxtFolha = "2"
    ListaDet = ""
    TxtColuna = "132"
    TxtLinhasPag = 66
    TxtPagLivro = 500
    TxtArquivo = UCase("C:\Linner\ContDiarioMag.Txt")
    TxtDestino = "F:\DIARIO.TXT"
    CaminhoGeraTxt = "DIARIO.TXT"
    FraCod.Left = 600
    FraCod.Top = 180
    FraCod.Visible = False
    FraDados.Left = 50
    FraDados.Top = 200
    FraDados.Visible = True
    DoEvents
End Sub
Private Sub CmdCancel_Click()
    Unload Me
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
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
End Sub
Private Sub TxtArquivo_LostFocus()
    TestaArquivo
    TxtArquivo.BackColor = &H80000005
End Sub
Private Sub CmdFiltrar_Click()
    Filtrar
End Sub
Private Sub CmdLocalizar_Click()
    Me.Hide
    '*****************************************************************************
    ' Arq= GetSetting(appname:=App.Title, section:="Arqss", Key:="FluxoExe", Default:=Drive+"\ArqTmp\Exe\")
    CdlAbrir.InitDir = "C:\LINNER\*.Txt"
    CdlAbrir.Filter = "Texto(*.Txt) | " + "*.Txt"
    CdlAbrir.FileName = ""
    CdlAbrir.ShowOpen
    '*****************************************************************************
    NomArq = CdlAbrir.FileName
    For A = Len(NomArq) To 1 Step -1
        If Mid(NomArq, A, 1) = "\" Then Exit For
    Next
    ' SaveSetting appname:=App.Title, section:="Arqss", Key:="FluxoExe", setting:=Left(NomArq, A)
    '*****************************************************************************
    If Len(NomArq) = 0 Then CmdCancel.SetFocus: Exit Sub
    Programa = Mid(NomArq, A)
    Barra = 0
    For A = Len(NomArq) To 1 Step -1
        If Mid(NomArq, A, 1) = "\" Then
           Barra = Barra + 1
           If Barra = 2 Then
                ArqDes = Right(NomArq, Len(NomArq) - A)
                ArqDes = Mid(Left(ArqDes, Len(ArqDes) - 4), 5)
                Exit For
           End If
        End If
    Next A
    Me.Show
    DoEvents
    TxtArquivo = UCase(NomArq)
    TxtArquivo.SetFocus
    Exit Sub
1000
    End
End Sub
Private Sub TxtLivro_GotFocus()
    TxtLivro.SelStart = 0
    TxtLivro.SelLength = Len(TxtLivro)
    TxtLivro.BackColor = &H80000016
End Sub
Private Sub TxtLivro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
End Sub
Private Sub TxtLivro_LostFocus()
    TxtLivro.BackColor = &H80000005
End Sub
Private Sub TxtFolha_GotFocus()
    TxtFolha.SelStart = 0
    TxtFolha.SelLength = Len(TxtFolha)
    TxtFolha.BackColor = &H80000016
End Sub
Private Sub TxtFolha_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
End Sub
Private Sub TxtFolha_LostFocus()
    TxtFolha.BackColor = &H80000005
End Sub
Private Sub TxtColuna_GotFocus()
    TxtColuna.SelStart = 0
    TxtColuna.SelLength = Len(TxtColuna)
    TxtColuna.BackColor = &H80000016
End Sub
Private Sub TxtColuna_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
End Sub
Private Sub TxtColuna_LostFocus()
    TxtColuna.BackColor = &H80000005
    TestaArquivo
End Sub
Private Sub TxtPagLivro_GotFocus()
    TxtPagLivro.SelStart = 0
    TxtPagLivro.SelLength = Len(TxtPagLivro)
    TxtPagLivro.BackColor = &H80000016
End Sub
Private Sub TxtPagLivro_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
End Sub
Private Sub TxtPagLivro_LostFocus()
    TxtPagLivro.BackColor = &H80000005
End Sub
Private Sub TxtLinhasPag_GotFocus()
    TxtLinhasPag.SelStart = 0
    TxtLinhasPag.SelLength = Len(TxtLinhasPag)
    TxtLinhasPag.BackColor = &H80000016
End Sub
Private Sub TxtLinhasPag_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
End Sub
Private Sub TxtLinhasPag_LostFocus()
    TxtLinhasPag.BackColor = &H80000005
End Sub
Private Sub TxtDestino_GotFocus()
    TxtDestino.SelStart = 0
    TxtDestino.SelLength = Len(TxtDestino)
    TxtDestino.BackColor = &H80000016
End Sub
Private Sub TxtDestino_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
End Sub
Private Sub TxtDestino_LostFocus()
    TxtDestino.BackColor = &H80000005
End Sub
Private Sub Filtrar()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    On Error Resume Next
    DataIni = "01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    MaxData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YYYY")
    For A = 1 To 31
        If Format(CDate(TblWorkEmp("Data") + A), "MMYY") <> Format(CDate(TblWorkEmp("Data")), "MMYY") Then Exit For
        MaxData = Format(CDate(TblWorkEmp("Data") + A), "DD/MM/YYYY")
    Next A
    MascTip = "##/##/####": MascCpo = MaxData: Mascara: DataFin = MascRet
    TxtDataMin = DataIni
    TxtDataMax = DataFin
    '****************************************************************************************************************************
    MascTip = "##/##/####": MascCpo = DataIni: Mascara: DataMinSql = MascRetSql
    MascTip = "##/##/####": MascCpo = DataFin: Mascara: DataMaxSql = MascRetSql
    '****************************************************************************************************************************
    SQL = "SELECT MIN(Registro) FROM ContLancamento "
    SQL = SQL + " WHERE "
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND "
    SQL = SQL + " Data BETWEEN " + DataMinSql + " AND " + DataMaxSql
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtRegistroMin = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Max(Registro) FROM ContLancamento "
    SQL = SQL + " WHERE "
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND "
    SQL = SQL + " Data BETWEEN " + DataMinSql + " AND " + DataMaxSql
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtRegistroMax = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT MIN(Lote) FROM ContLancamento "
    SQL = SQL + " WHERE "
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND "
    SQL = SQL + " Data BETWEEN " + DataMinSql + " AND " + DataMaxSql
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtLoteMin = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = "SELECT Max(Lote) FROM ContLancamento "
    SQL = SQL + " WHERE "
    SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    SQL = SQL + " AND "
    SQL = SQL + " Data BETWEEN " + DataMinSql + " AND " + DataMaxSql
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtLoteMax = TblCons(0)
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT MIN(Classificacao) FROM ( " + Chr(13)
    SQL = SQL + " SELECT MIN(ContPlano.Classificacao) AS Classificacao FROM ContLancamento, ContPlano " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " ContLancamento.Debite = ContPlano.Redutor " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContPlano.Classificacao >= " + AspTip + "0" + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContPlano.Elementar >= " + MSqlStr("E") + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Empresa = ContPlano.Empresa " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Data BETWEEN " + DataMinSql + " AND " + DataMaxSql + Chr(13)
    SQL = SQL + " UNION " + Chr(13)
    SQL = SQL + " SELECT MIN(ContPlano.Classificacao) AS Classificacao   FROM ContLancamento, ContPlano " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " ContLancamento.Credite = ContPlano.Redutor " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContPlano.Classificacao >= " + AspTip + "0" + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Empresa = ContPlano.Empresa " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Data BETWEEN " + DataMinSql + " AND " + DataMaxSql + Chr(13)
    SQL = SQL + " )"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtContaMin = MNull(TblCons(0))
    Set TblCons = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT Max(Classificacao) FROM (" + Chr(13)
    SQL = SQL + " SELECT Max(ContPlano.Classificacao) AS Classificacao FROM ContLancamento, ContPlano " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " ContLancamento.Debite = ContPlano.Redutor " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContPlano.Classificacao >= " + AspTip + "0" + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Empresa = ContPlano.Empresa " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContPlano.Elementar >= " + MSqlStr("E") + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Data BETWEEN " + DataMinSql + " AND " + DataMaxSql + Chr(13)
    SQL = SQL + " UNION " + Chr(13)
    SQL = SQL + " SELECT Max(ContPlano.Classificacao) AS Classificacao  FROM  ContLancamento, ContPlano " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " ContLancamento.Credite = ContPlano.Redutor " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContPlano.Classificacao >= " + AspTip + "0" + AspTip + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Empresa = ContPlano.Empresa " + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND " + Chr(13)
    SQL = SQL + " ContLancamento.Data BETWEEN " + DataMinSql + " AND " + DataMaxSql + Chr(13)
    SQL = SQL + " )"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    TxtContaMax = MNull(TblCons(0))
    Set TblCons = Nothing
     Screen.MousePointer = 0
End Sub
Private Sub TxtRegistroMin_GotFocus()
    TxtRegistroMin.SelStart = 0
    TxtRegistroMin.SelLength = Len(TxtRegistroMin)
End Sub
Private Sub TxtRegistroMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegistroMin = ""
        FocoPoint = True
        Set Foco = Me.TxtRegistroMin
        FrmGridCadCliente.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegistroMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdCancel_Click: Exit Sub
    KeyAscii = Asc(UCase$(Chr$(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtRegistroMin_LostFocus()
    MensStatusBar ""
    If TxtRegistroMin <> "" Then
        MascTip = "##########": MascCpo$ = TxtRegistroMin: Mascara: TxtRegistroMin = MascRet
    End If
End Sub
Private Sub TxtRegistroMax_GotFocus()
    TxtRegistroMax.SelStart = 0
    TxtRegistroMax.SelLength = Len(TxtRegistroMax)
End Sub
Private Sub TxtRegistroMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtRegistroMax = ""
        FocoPoint = True
        Set Foco = Me.TxtRegistroMax
        FrmGridCadCliente.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtRegistroMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then CmdCancel_Click: Exit Sub
    KeyAscii = Asc(UCase$(Chr$(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then
        KeyAscii = 0
        Sendkeys "{TAB}"
    End If
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtRegistroMax_LostFocus()
    MensStatusBar ""
    If TxtRegistroMax <> "" Then
        MascTip = "##########": MascCpo$ = TxtRegistroMax: Mascara: TxtRegistroMax = MascRet
        If TxtRegistroMax < TxtRegistroMin Then TxtRegistroMin.SetFocus
    End If
End Sub
Private Sub TxtDataMin_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDataMin.SelStart = 0
    TxtDataMin.SelLength = Len(TxtDataMin)
    TxtDataMin.BackColor = &H80000016
End Sub
Private Sub TxtDataMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMin_LostFocus()
    MensStatusBar ""
    If Len(TxtDataMin) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDataMin: Mascara: TxtDataMin = MascRet
    End If
    TxtDataMin.BackColor = &H80000005
End Sub
Private Sub TxtDataMax_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtDataMax.SelStart = 0
    TxtDataMax.SelLength = Len(TxtDataMax)
    TxtDataMax.BackColor = &H80000016
End Sub
Private Sub TxtDataMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtDataMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtDataMax_LostFocus()
    MensStatusBar ""
    If Len(TxtDataMax) <> 0 Then
        MascTip = "##/##/####": MascCpo = TxtDataMax: Mascara: TxtDataMax = MascRet
    End If
    TxtDataMax.BackColor = &H80000005
End Sub
Private Sub TxtLoteMin_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtLoteMin.SelStart = 0
    TxtLoteMin.SelLength = Len(TxtLoteMin)
    TxtLoteMin.BackColor = &H80000016
End Sub
Private Sub TxtLoteMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLoteMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtLoteMin_LostFocus()
    MensStatusBar ""
    If Len(TxtLoteMin) <> 0 Then
        MascTip = "######": MascCpo = TxtLoteMin: Mascara: TxtLoteMin = MascRet
    End If
    TxtLoteMin.BackColor = &H80000005
End Sub
Private Sub TxtLoteMax_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtLoteMax.SelStart = 0
    TxtLoteMax.SelLength = Len(TxtLoteMax)
    TxtLoteMax.BackColor = &H80000016
End Sub
Private Sub TxtLoteMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtLoteMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtLoteMax_LostFocus()
    MensStatusBar ""
    If Len(TxtLoteMax) <> 0 Then
        MascTip = "######": MascCpo = TxtLoteMax: Mascara: TxtLoteMax = MascRet
    End If
    TxtLoteMax.BackColor = &H80000005
End Sub
Private Sub TxtContaMin_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtContaMin.SelStart = 0
    TxtContaMin.SelLength = Len(TxtContaMin)
    TxtContaMin.BackColor = &H80000016
End Sub
Private Sub TxtContaMin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtContaMin = ""
        FocoPoint = True
        Set Foco = Me.TxtContaMin
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtContaMin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtContaMin_LostFocus()
    MensStatusBar ""
    If Len(TxtContaMin) <> 0 Then
        If Len(TxtContaMin) <= 7 Then
            MascTip = "#####-#": MascCpo = Right(TxtContaMin, 7): Mascara
            SQL = "SELECT Classificacao FROM ContPlano " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Redutor = " + MSqlStr(MascRet)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then TxtContaMin = TblCons("Classificacao")
            Set TblCons = Nothing
        End If
        MascTip = "9############": MascCpo = TxtContaMin: Mascara: TxtContaMin = Left(Trim(MascRet), 11) + "-" + Right(MascRet, 1)
    End If
    TxtContaMin.BackColor = &H80000005
End Sub
Private Sub TxtContaMax_GotFocus()
    MensStatusBar "[F1]-Grid"
    TxtContaMax.SelStart = 0
    TxtContaMax.SelLength = Len(TxtContaMax)
    TxtContaMax.BackColor = &H80000016
End Sub
Private Sub TxtContaMax_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyF1 Or KeyCode = vbKeyF9 Then
        TxtContaMax = ""
        FocoPoint = True
        Set Foco = Me.TxtContaMax
        FrmGridContPlano.Show
    End If
    If KeyCode = vbKeyUp Then Sendkeys "+{TAB}"
    If KeyCode = vbKeyDown Then Sendkeys "{TAB}"
End Sub
Private Sub TxtContaMax_KeyPress(KeyAscii As Integer)
    If KeyAscii = 27 Then
        Unload Me
        Exit Sub
    End If
    KeyAscii = Asc(UCase$(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}"
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0
End Sub
Private Sub TxtContaMax_LostFocus()
    MensStatusBar ""
    If Len(TxtContaMax) <> 0 Then
        If Len(TxtContaMax) <= 7 Then
            MascTip = "#####-#": MascCpo = Right(TxtContaMax, 7): Mascara
            SQL = "SELECT Classificacao FROM ContPlano " + Chr(13)
            SQL = SQL + " WHERE " + Chr(13)
            SQL = SQL + " Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
            SQL = SQL + " AND " + Chr(13)
            SQL = SQL + " Redutor = " + MSqlStr(MascRet)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If Not (TblCons.EOF) Then TxtContaMax = TblCons("Classificacao")
            Set TblCons = Nothing
        End If
        MascTip = "9############": MascCpo = TxtContaMax: Mascara: TxtContaMax = Left(Trim(MascRet), 11) + "-" + Right(MascRet, 1)
    End If
    TxtContaMax.BackColor = &H80000005
End Sub
Private Sub CmdTxt_Click(Index As Integer)
    If Index = 0 Then
       If TxtRegistroMin = "" Then TxtRegistroMin.SetFocus: Exit Sub
       If TxtRegistroMax = "" Then TxtRegistroMax.SetFocus: Exit Sub
       If TxtDataMin = "" Then TxtDataMin.SetFocus: Exit Sub
       If TxtDataMax = "" Then TxtDataMax.SetFocus: Exit Sub
       If TxtLoteMin = "" Then TxtLoteMin.SetFocus: Exit Sub
       If TxtLoteMax = "" Then TxtLoteMax.SetFocus: Exit Sub
       If TxtContaMin = "" Then TxtContaMin.SetFocus: Exit Sub
       If TxtContaMax = "" Then TxtContaMax.SetFocus: Exit Sub
       ContDiarioArqMag
    End If
    If Index = 1 Then
       Termometro.Visible = False
       FraCod.Visible = True
       FraDados.Visible = False
       TestaArquivo
    End If
    If Index = 2 Then
       Unload Me
    End If
End Sub
Private Sub ContDiarioArqMag()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + "T" + UsuarioCodigo + "_ContDiarioRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContDiarioRel" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " AS  " + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " ContLancamento.Registro as Registro ," + Chr(13)
    SQL = SQL + " ContLancamento.Empresa as Empresa ," + Chr(13)
    SQL = SQL + " ContLancamento.Data as Data ," + Chr(13)
    SQL = SQL + " ContLancamento.Lote as Lote ," + Chr(13)
    SQL = SQL + " ContPlano.Classificacao  AS Classificacao ," + Chr(13)
    SQL = SQL + " ContLancamento.Debite  AS Debite ," + Chr(13)
    SQL = SQL + " ContPlano.Classificacao  AS ClassificacaoDebite ," + Chr(13)
    SQL = SQL + " ContPlano.Descricao AS DescricaoDebite ," + Chr(13)
    SQL = SQL + AspTip + "00000-0" + AspTip + " AS Credite ," + Chr(13)
    SQL = SQL + AspTip + Space(13) + AspTip + " AS ClassificacaoCredite  ," + Chr(13)
    SQL = SQL + AspTip + Space(50) + AspTip + " AS DescricaoCredite  ," + Chr(13)
    SQL = SQL + " ContLancamento.Valor AS VrDebite ," + Chr(13)
    SQL = SQL + " 0 AS VrCredite ," + Chr(13)
    SQL = SQL + " ContLancamento.Historico AS Historico" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " ContLancamento," + Chr(13)
    SQL = SQL + " ContPlano " + Chr(13)
    SQL = SQL + " WHERE ContLancamento.Debite = ContPlano.Redutor " + Chr(13)
    SQL = SQL + " AND   ContLancamento.Empresa = ContPlano.Empresa " + Chr(13)
    SQL = SQL + " AND   ContLancamento.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   ContLancamento.Registro BETWEEN " + AspTip + TxtRegistroMin + AspTip + " AND " + AspTip + TxtRegistroMax + AspTip + Chr(13)
    MascTip = "##/##/####": MascCpo = TxtDataMin: Mascara: DataMin = MascRetSql
    MascTip = "##/##/####": MascCpo = TxtDataMax: Mascara: DataMax = MascRetSql
    SQL = SQL + " AND   ContLancamento.Data BETWEEN " + DataMin + " AND " + DataMax + Chr(13)
    SQL = SQL + " AND   ContLancamento.Lote BETWEEN " + AspTip + TxtLoteMin + AspTip + " AND " + AspTip + TxtLoteMax + AspTip + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_ContDiarioRel" + Chr(13)
    SQL = SQL + " NOLOGGING" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + " ContLancamento.Registro ," + Chr(13)
    SQL = SQL + " ContLancamento.Empresa as Empresa ," + Chr(13)
    SQL = SQL + " ContLancamento.Data as Data ," + Chr(13)
    SQL = SQL + " ContLancamento.Lote as Lote ," + Chr(13)
    SQL = SQL + " ContPlano.Classificacao  AS Classificacao ," + Chr(13)
    SQL = SQL + AspTip + "00000-0" + AspTip + " AS  Debite ," + Chr(13)
    SQL = SQL + AspTip + Space(13) + AspTip + " AS ClassificacaoDebite  ," + Chr(13)
    SQL = SQL + AspTip + Space(50) + AspTip + " AS DescricaoDebite  ," + Chr(13)
    SQL = SQL + " ContLancamento.Credite  AS Credite ," + Chr(13)
    SQL = SQL + " ContPlano.Classificacao  AS ClassificacaoCredite ," + Chr(13)
    SQL = SQL + " ContPlano.Descricao AS DescricaoCredite ," + Chr(13)
    SQL = SQL + " 0 AS VrDebite ," + Chr(13)
    SQL = SQL + " ContLancamento.Valor AS VrCredite ," + Chr(13)
    SQL = SQL + " ContLancamento.Historico AS Historico" + Chr(13)
    SQL = SQL + " FROM  ContLancamento,ContPlano " + Chr(13)
    SQL = SQL + " WHERE ContLancamento.Credite = ContPlano.Redutor " + Chr(13)
    SQL = SQL + " AND   ContLancamento.Empresa = ContPlano.Empresa " + Chr(13)
    SQL = SQL + " AND   ContLancamento.Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   ContLancamento.Registro BETWEEN " + AspTip + TxtRegistroMin + AspTip + " AND " + AspTip + TxtRegistroMax + AspTip + Chr(13)
    MascTip = "##/##/####": MascCpo = TxtDataMin: Mascara: DataMin = MascRetSql
    MascTip = "##/##/####": MascCpo = TxtDataMax: Mascara: DataMax = MascRetSql
    SQL = SQL + " AND   ContLancamento.Data BETWEEN " + DataMin + " AND " + DataMax + Chr(13)
    SQL = SQL + " AND   ContLancamento.Lote BETWEEN " + AspTip + TxtLoteMin + AspTip + " AND " + AspTip + TxtLoteMax + AspTip + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Classificacao ON " + "T" + UsuarioCodigo + "_ContDiarioRel (Classificacao) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DELETE " + "T" + UsuarioCodigo + "_ContDiarioRel WHERE Classificacao <  " + MSqlStr(TxtContaMin) + " OR Classificacao >  " + MSqlStr(TxtContaMax)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Hide
    '****************************************************************************************************************************
    ImprimirTxt.Connect = "DSN=" + ServicoOracle + ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle
    ImprimirTxt.ReportFileName = CaminhoRelatorio + "ContDiarioArqMag.Rpt"
    ImprimirTxt.PrintFileName = "C:\Linner\ContDiarioMag.Txt"
    ImprimirTxt.Destination = crptToFile
    On Error GoTo 1000
    ImprimirTxt.Action = 1
    ' '****************************************************************************************************************************
    Screen.MousePointer = 0
    ' '****************************************************************************************************************************
    Termometro.Visible = False
    FraCod.Visible = True
    FraDados.Visible = False
    '****************************************************************************************************************************
    Me.Show
    TestaArquivo
    Exit Sub
1000
    Screen.MousePointer = 0
    Unload Me
End Sub
Private Sub ChkRegua_Click()
    TestaArquivo
End Sub
Private Sub TestaArquivo()
    Dim ColPos(20) As Integer
    Dim ColTit(20) As String
    Dim ColTam(20) As Integer
    Dim ColLCR(20) As String
    
    Dim ColDet(20, 99) As String
    
    Dim Heard As String
    Dim Title As String
    
    Dim ColQtd As Integer
    Dim ColIdx As Integer
    Dim LinIdx As Integer
    Dim WW As String
   
     
    If TxtArquivo = "" Then Exit Sub
    If Not (ArquivExiste(TxtArquivo)) Then
       MsgBox "Arquivo Não Cadastrado", vbInformation, "Atenção"
       TxtArquivo.SetFocus
    Else
        Title = ""
        ListaDet = ""
        '------------------------------------------------------
        '                        REGUA
        '------------------------------------------------------
        If ChkRegua.Value = 1 Then
            '------------------------------------------------------
            ListaDet = ListaDet + String(TxtColuna, "-") + vbCrLf
            For A = 10 To TxtColuna Step 10
                ListaDet = ListaDet + Right(Space(10) + CStr(Int(A / 10)), 10)
            Next A
            ListaDet = ListaDet + vbCrLf
            For A = 1 To TxtColuna
                ListaDet = ListaDet + Right(CStr(A), 1)
            Next A
            ListaDet = ListaDet + vbCrLf
            ListaDet = ListaDet + String(TxtColuna, "-") + vbCrLf
            '------------------------------------------------------
        End If
        '------------------------------------------------------
        Open TxtArquivo For Input As #1
        '------------------------------------------------------
        '                        HEADER
        '------------------------------------------------------
        Line Input #1, WW
        If Left(WW, 2) = "#H" Then
            Heard = Trim(Mid(WW, InStr(WW, " ")))
        End If
        ColQtd = 0
        '------------------------------------------------------
        '                        COLUNAS
        '------------------------------------------------------
        For A = 0 To 20
            If Left(WW, 2) = "#C" Then
                ColIdx = Mid(WW, 3, 2)
                ColTit(ColIdx) = Trim(Mid(WW, InStr(WW, " ")))
                ColPos(ColIdx) = Mid(WW, 6, 3)
                ColTam(ColIdx) = Mid(WW, 10, 3) - Mid(WW, 6, 3) + 1
                ColLCR(ColIdx) = Mid(WW, 14, 1)
                '------------------------------------------------------
                ColQtd = ColQtd + 1
            End If
            Line Input #1, WW
            If Left(WW, 2) <> "#C" Then Exit For
        Next A
        '------------------------------------------------------
        '                        TAMANHO
        '------------------------------------------------------
        For A = 1 To ColQtd
            If A <> ColQtd Then
               Tam = ColPos(A + 1) - ColPos(A)
            Else
               Tam = TxtColuna - ColPos(A) + 1
            End If
            If ColTam(A) < Tam Then ColTam(A) = Tam
        Next A
        '------------------------------------------------------
        '                        TITULO
        '------------------------------------------------------
        For ColIdx = 1 To ColQtd
            '------------------------------------------------------
            If ColIdx <> ColQtd Then
               Tam = ColTam(ColIdx)
            Else
              '------------------------------------------------------
               Tam = TxtColuna - Len(Title)
            End If
            '------------------------------------------------------
            If ColLCR(ColIdx) = "L" Then
               Title = Title + Left(Trim(ColTit(ColIdx)) + Space(Tam), Tam)
            End If
            If ColLCR(ColIdx) = "C" Then
               Title = Title + MCenterSt(Trim(ColTit(ColIdx)), Tam - 1) + " "
            End If
            If ColLCR(ColIdx) = "R" Then
               Title = Title + Right(Space(Tam) + Trim(ColTit(ColIdx)), Tam)
            End If
        Next ColIdx
        Title = Left(Title, TxtColuna)
        ListaDet = ListaDet + Title + vbCrLf
        ListaDet = ListaDet + String(TxtColuna, "-") + vbCrLf
        '------------------------------------------------------
        '                        DETALHE
        '------------------------------------------------------
        LinIdx = 0
        For A = 1 To 200
            If Trim(WW) <> "" Then
                If Left(WW, 4) = "#D01" Then
                   GoSub MontarLinha
                End If
                '------------------------------------------------------
                Det = "": If InStr(WW, " ") <> 0 Then Det = Trim(Mid(WW, InStr(WW, " ")))
                '------------------------------------------------------
                If Left(WW, 2) = "#D" Then
                   LinIdx = 0
                   ColIdx = Mid(WW, 3, 2)
                End If
                '------------------------------------------------------
                LinIdx = LinIdx + 1
                ColDet(ColIdx, LinIdx) = Det
            End If
            Line Input #1, WW
        Next A
        '------------------------------------------------------
        GoSub MontarLinha
        Close
    End If
    Exit Sub
MontarLinha:
   For ColIdx = 1 To ColQtd
        Det = ""
        For LinIdx = 1 To 99
           Det = Det + ColDet(ColIdx, LinIdx) + " "
           ColDet(ColIdx, LinIdx) = ""
        Next LinIdx
        '------------------------------------------------------
        Det = Trim(Det): Det = ReplaceAll(Det, "  ", " ")
        DetTmp = "": DetTam = 0: DetSpc = 0: DetSpcTmp = 0: LinIdx = 0
        '------------------------------------------------------
        If InStr(Det, "§") <> 0 Then
           Det = Trim(Replace(Det, " §", "§"))
        End If
        Letra = 1
        While (Letra <= Len(Det))
            DetTmp = DetTmp + Replace(Mid(Det, Letra, 1), "§", "")
            If Mid(Det, Letra, 1) = "§" Or Mid(Det, Letra, 1) = " " Or Mid(Det, Letra, 1) = "." Or Mid(Det, Letra, 1) = "-" Or Mid(Det, Letra, 1) = ":" Then
               DetSpc = Letra
               DetSpcTmp = Len(DetTmp)
            End If
            If Mid(Det, Letra, 1) <> "§" Then DetTam = DetTam + 1
            If Mid(Det, Letra, 1) = "§" Or DetTam >= ColTam(ColIdx) Then
               If DetSpcTmp <> 0 Then
                   LinIdx = LinIdx + 1
                   ColDet(ColIdx, LinIdx) = Trim(Left(DetTmp, DetSpcTmp))
                   Letra = DetSpc
               Else
                   LinIdx = LinIdx + 1
                   ColDet(ColIdx, LinIdx) = Trim(DetTmp)
               End If
               DetTmp = "": DetTam = 0: DetSpcTmp = 0
            End If
            Letra = Letra + 1
        Wend
        LinIdx = LinIdx + 1
        ColDet(ColIdx, LinIdx) = Trim(DetTmp)
        '------------------------------------------------------
        For Linha = 1 To LinIdx
            DetTam = 0
            For AA = 1 To ColIdx - 1
                DetTam = DetTam + Len(ColDet(AA, Linha))
            Next AA
            '------------------------------------------------------
            If ColIdx <> ColQtd Then
               Tam = ColTam(ColIdx)
            Else
              Tam = TxtColuna - DetTam
            End If
            '------------------------------------------------------
            If ColLCR(ColIdx) = "L" Then
                 ColDet(ColIdx, Linha) = Left(Trim(ColDet(ColIdx, Linha)) + Space(Tam), Tam)
            End If
            If ColLCR(ColIdx) = "C" Then
                 ColDet(ColIdx, Linha) = MCenterSt(Trim(ColDet(ColIdx, Linha)), Tam - 1) + " "
            End If
            If ColLCR(ColIdx) = "R" Then
                 ColDet(ColIdx, Linha) = Right(Space(Tam) + Trim(ColDet(ColIdx, Linha)), Tam)
            End If
            '------------------------------------------------------
             Det = Det + ColDet(ColIdx, Linha)
            '------------------------------------------------------
        Next Linha
    Next ColIdx
    For LinIdx = 1 To 99
        Det = ""
        For ColIdx = 1 To ColQtd
           '------------------------------------------------------
            If ColIdx <> ColQtd Then
               Tam = ColTam(ColIdx)
            Else
              Tam = TxtColuna - DetTam
            End If
            '------------------------------------------------------
            Det = Det + Left(ColDet(ColIdx, LinIdx) + Space(Tam), Tam)
            ColDet(ColIdx, LinIdx) = ""
        Next ColIdx
        If Trim(Det) <> "" Then
           ListaDet = ListaDet + Left(Det, TxtColuna) + vbCrLf
        Else
           Exit For
        End If
    Next LinIdx
    Return
End Sub
Private Sub CmdOK_Click()
    Dim ColPos(20) As Integer
    Dim ColTit(20) As String
    Dim ColTam(20) As Integer
    Dim ColTamFood(20) As Integer
    Dim ColLCR(20) As String
    
    Dim ColDet(20, 99) As String
    
    Dim Heard As String
    Dim Title As String
    
    Dim ColQtd As Integer
    Dim ColIdx As Integer
    Dim LinIdx As Integer
    Dim WW As String
    
    
    Dim Fother As Boolean
    Fother = False
   
     
    If TxtArquivo = "" Then Exit Sub
    If Not (ArquivExiste(TxtArquivo)) Then
       MsgBox "Arquivo Não Cadastrado", vbInformation, "Atenção"
       TxtArquivo.SetFocus
    Else
        Title = ""
        '------------------------------------------------------
        Termometro.Value = 0
        Termometro.Min = 0
        Termometro.Max = FileLen(TxtArquivo)
        Termometro.Visible = True
        Open TxtArquivo For Input As #1
        Open TxtDestino For Output As #2
        '------------------------------------------------------
        '                        HEADER
        '------------------------------------------------------
        Line Input #1, WW
        Termometro.Value = Termometro.Value + Len(WW)
        '------------------------------------------------------
        If Left(WW, 2) = "#H" Then
            SQL = "SELECT *  FROM CadEmpresa "
            SQL = SQL + " WHERE "
            SQL = SQL + " Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            Dts = Trim(Mid(WW, InStr(WW, " ")))
            Head = Left(TblCons("Codigo") + "-" + TblCons("Nome") + "    CNPJ:" + TblCons("Cnpj") + "              DIARIO CONTABIL" + Space(TxtColuna), TxtColuna - Len(Dts)) + Dts
        End If
        '------------------------------------------------------
        ColQtd = 0
        '------------------------------------------------------
        '                        COLUNAS
        '------------------------------------------------------
        For A = 0 To 20
            If Left(WW, 2) = "#C" Then
                ColIdx = Mid(WW, 3, 2)
                ColTit(ColIdx) = Trim(Mid(WW, InStr(WW, " ")))
                ColPos(ColIdx) = Mid(WW, 6, 3)
                ColTam(ColIdx) = Mid(WW, 10, 3) - Mid(WW, 6, 3) + 1
                ColTamFood(ColIdx) = Mid(WW, 10, 3) - Mid(WW, 6, 3) + 1
                ColLCR(ColIdx) = Mid(WW, 14, 1)
                '------------------------------------------------------
                ColQtd = ColQtd + 1
            End If
            Line Input #1, WW
            Termometro.Value = Termometro.Value + Len(WW)
            If Left(WW, 2) <> "#C" Then Exit For
        Next A
        '------------------------------------------------------
        '                        TAMANHO
        '------------------------------------------------------
        For A = 1 To ColQtd
            If A <> ColQtd Then
               Tam = ColPos(A + 1) - ColPos(A)
            Else
               Tam = TxtColuna - ColPos(A) + 1
            End If
            If ColTam(A) < Tam Then ColTam(A) = Tam
        Next A
        '------------------------------------------------------
        '                        TITULO
        '------------------------------------------------------
        For ColIdx = 1 To ColQtd
            '------------------------------------------------------
            If ColIdx <> ColQtd Then
               Tam = ColTam(ColIdx)
            Else
              '------------------------------------------------------
               Tam = TxtColuna - Len(Title)
            End If
            '------------------------------------------------------
            If ColLCR(ColIdx) = "L" Then
               Title = Title + Left(Trim(ColTit(ColIdx)) + Space(Tam), Tam)
            End If
            If ColLCR(ColIdx) = "C" Then
               Title = Title + MCenterSt(Trim(ColTit(ColIdx)), Tam - 1) + " "
            End If
            If ColLCR(ColIdx) = "R" Then
               Title = Title + Right(Space(Tam) + Trim(ColTit(ColIdx)), Tam)
            End If
        Next ColIdx
        Title = Left(Title, TxtColuna)
        '------------------------------------------------------
        NumLinha = 0: NumFolha = TxtFolha: NumLivro = TxtLivro
        GoSub Header
        '------------------------------------------------------
        '                        DETALHE
        '------------------------------------------------------
        LinIdx = 0
        While Not (Left(WW, 2) = "#F")
            If Trim(WW) <> "" Then
                If Left(WW, 4) = "#D01" Then
                   GoSub MontarLinha
                End If
                '------------------------------------------------------
                Det = "": If InStr(WW, " ") <> 0 Then Det = Trim(Mid(WW, InStr(WW, " ")))
                '------------------------------------------------------
                If Left(WW, 2) = "#D" Then
                   LinIdx = 0
                   ColIdx = Mid(WW, 3, 2)
                End If
                '------------------------------------------------------
                LinIdx = LinIdx + 1
                ColDet(ColIdx, LinIdx) = Det
            End If
            Line Input #1, WW
            Termometro.Value = Termometro.Value + Len(WW)
            DoEvents
        Wend
        '------------------------------------------------------
        GoSub MontarLinha
        '------------------------------------------------------
        GoSub Footer
        Termometro.Value = Termometro.Max
        Termometro.Visible = False
        Close
        RetVal = Shell("NOTEPAD.EXE " + TxtDestino, vbMaximizedFocus)
    End If
    Exit Sub
MontarLinha:
   For ColIdx = 1 To ColQtd
        Det = ""
        For LinIdx = 1 To 99
           Det = Det + ColDet(ColIdx, LinIdx) + " "
           ColDet(ColIdx, LinIdx) = ""
        Next LinIdx
        '------------------------------------------------------
        Det = Trim(Det): Det = ReplaceAll(Det, "  ", " ")
        DetTmp = "": DetTam = 0: DetSpc = 0: DetSpcTmp = 0: LinIdx = 0
        '------------------------------------------------------
        If InStr(Det, "§") <> 0 Then
           Det = Trim(Replace(Det, " §", "§"))
        End If
        Letra = 1
        While (Letra <= Len(Det))
            DetTmp = DetTmp + Replace(Mid(Det, Letra, 1), "§", "")
            If Mid(Det, Letra, 1) = "§" Or Mid(Det, Letra, 1) = " " Or Mid(Det, Letra, 1) = "." Or Mid(Det, Letra, 1) = "-" Or Mid(Det, Letra, 1) = ":" Then
               DetSpc = Letra
               DetSpcTmp = Len(DetTmp)
            End If
            If Mid(Det, Letra, 1) <> "§" Then DetTam = DetTam + 1
            If Mid(Det, Letra, 1) = "§" Or DetTam >= ColTam(ColIdx) Then
               If DetSpcTmp <> 0 Then
                   LinIdx = LinIdx + 1
                   ColDet(ColIdx, LinIdx) = Trim(Left(DetTmp, DetSpcTmp))
                   Letra = DetSpc
               Else
                   LinIdx = LinIdx + 1
                   ColDet(ColIdx, LinIdx) = Trim(DetTmp)
               End If
               DetTmp = "": DetTam = 0: DetSpcTmp = 0
            End If
            Letra = Letra + 1
        Wend
        LinIdx = LinIdx + 1
        ColDet(ColIdx, LinIdx) = Trim(DetTmp)
        '------------------------------------------------------
        For Linha = 1 To LinIdx
            DetTam = 0
            For AA = 1 To ColIdx - 1
                DetTam = DetTam + Len(ColDet(AA, Linha))
            Next AA
            '------------------------------------------------------
            If Fother = True And ColLCR(ColIdx) = "R" Then
               Tam = ColTam(ColIdx)
            Else
                If ColIdx <> ColQtd Then
                   Tam = ColTam(ColIdx)
                Else
                  Tam = TxtColuna - DetTam
                End If
            End If
            '------------------------------------------------------
            If ColLCR(ColIdx) = "L" Then
                 ColDet(ColIdx, Linha) = Left(Trim(ColDet(ColIdx, Linha)) + Space(Tam), Tam)
            End If
            If ColLCR(ColIdx) = "C" Then
                 ColDet(ColIdx, Linha) = MCenterSt(Trim(ColDet(ColIdx, Linha)), Tam - 1) + " "
            End If
            If ColLCR(ColIdx) = "R" Then
                 ColDet(ColIdx, Linha) = Right(Space(Tam) + Trim(ColDet(ColIdx, Linha)), Tam)
            End If
            '------------------------------------------------------
             Det = Det + ColDet(ColIdx, Linha)
            '------------------------------------------------------
        Next Linha
    Next ColIdx
    For LinIdx = 1 To 99
        Det = ""
        For ColIdx = 1 To ColQtd
           '------------------------------------------------------
           If Fother = True And ColLCR(ColIdx) = "R" Then
                Tam = ColTam(ColIdx)
           Else
                If ColIdx <> ColQtd Then
                   Tam = ColTam(ColIdx)
                Else
                  Tam = TxtColuna - DetTam
                End If
            End If
            '------------------------------------------------------
            Det = Det + Left(ColDet(ColIdx, LinIdx) + Space(Tam), Tam)
            ColDet(ColIdx, LinIdx) = ""
        Next ColIdx
        If Trim(Det) <> "" Then
           If Fother = False Then
               Print #2, Left(Det, TxtColuna)
           Else
               If Len(RTrim(Det)) <= TxtColuna Then
                  Print #2, Left(Det, TxtColuna)
               Else
                  Print #2, Right(Det, TxtColuna)
               End If
           End If
           NumLinha = NumLinha + 1
        Else
           Exit For
        End If
    Next LinIdx
    If NumLinha >= Val(TxtLinhasPag) Then GoSub Trailer:
    Return
Trailer:
    Print #2, String(TxtColuna, "=")
    Print #2, Chr(12)
Header:
    Print #2, String(TxtColuna, "=")
    Print #2, Head
    Print #2, String(TxtColuna, "=")
    Print #2, MCenterSt("LIVRO : " + MFormat(NumLivro, "99####") + "      " + "FOLHA : " + MFormat(NumFolha, "99####"), TxtColuna)
    Print #2,
    Print #2, Title
    Print #2, String(TxtColuna, "-")
    NumLinha = 0
    NumFolha = NumFolha + 1
    If NumFolha = TxtPagLivro Then
       NumFolha = 2
       NumLivro = NumLivro + 1
    End If
    Return
Footer:
    Print #2, String(TxtColuna, "-")
    '------------------------------------------------------
    Fother = True
    For A = 0 To 20
        ColTam(A) = ColTamFood(A)
    Next A
    '------------------------------------------------------
    LinIdx = 0
    While Not (EOF(1))
        '------------------------------------------------------
        Det = "": If InStr(WW, " ") <> 0 Then Det = Trim(Mid(WW, InStr(WW, " ")))
        '------------------------------------------------------
        ColIdx = Mid(WW, 3, 2)
        LinIdx = LinIdx + 1
        ColDet(ColIdx, LinIdx) = Det
        GoSub MontarLinha
        Line Input #1, WW
    Wend
    Print #2, String(TxtColuna, "=")
    Print #2, Chr(12)
    Return
End Sub
Private Sub CmdBusCam_Click()
    FocoPoint = True
    Set Foco = Me.TxtDestino
    FrmCaminho.Show
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub

