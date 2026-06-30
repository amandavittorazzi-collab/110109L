VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "crystl32.ocx"
Begin VB.Form FrmCartRelDoc 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Relação de Documentos a Receber por Devedores"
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
   Icon            =   "FrmCartRelDoc.frx":0000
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
         Left            =   120
         Picture         =   "FrmCartRelDoc.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   21
         ToolTipText     =   "Iniciar Filtro"
         Top             =   5220
         Width           =   4380
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   90
         Picture         =   "FrmCartRelDoc.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2760
         Picture         =   "FrmCartRelDoc.frx":0B9E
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
         WindowShowSearchBtn=   -1  'True
         WindowShowPrintSetupBtn=   -1  'True
      End
      Begin Threed.SSFrame FraRelatorio 
         Height          =   3150
         Left            =   105
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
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
            Height          =   2700
            Left            =   150
            Sorted          =   -1  'True
            TabIndex        =   2
            Top             =   360
            Width           =   4035
         End
      End
      Begin Threed.SSFrame FraSelecao 
         Height          =   6135
         Left            =   4590
         TabIndex        =   3
         Top             =   180
         Width           =   6825
         _Version        =   65536
         _ExtentX        =   12039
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
         Begin VB.ListBox ListaAssociado 
            BackColor       =   &H00E3FDFB&
            Height          =   1110
            Left            =   135
            Sorted          =   -1  'True
            TabIndex        =   33
            Top             =   4515
            Width           =   3000
         End
         Begin VB.ListBox ListaAssociadoSelecionado 
            BackColor       =   &H00E3FDFB&
            Height          =   1110
            Left            =   3705
            Sorted          =   -1  'True
            TabIndex        =   32
            Top             =   4515
            Width           =   3000
         End
         Begin VB.PictureBox CmdAssociadoOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3270
            Picture         =   "FrmCartRelDoc.frx":0EA8
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   31
            ToolTipText     =   "Filtrar"
            Top             =   5160
            Width           =   300
         End
         Begin VB.PictureBox CmdAssociadoNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3270
            Picture         =   "FrmCartRelDoc.frx":1072
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   30
            ToolTipText     =   "Remover Todos da Seleção"
            Top             =   4860
            Width           =   300
         End
         Begin VB.PictureBox CmdAssociadoTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3270
            Picture         =   "FrmCartRelDoc.frx":123C
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   29
            ToolTipText     =   "Selecionar Todos"
            Top             =   4560
            Width           =   300
         End
         Begin VB.ListBox ListaLocal 
            BackColor       =   &H00E3FDFB&
            Height          =   1110
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   26
            Top             =   3150
            Width           =   3000
         End
         Begin VB.ListBox ListaLocalSelecionado 
            BackColor       =   &H00E3FDFB&
            Height          =   1110
            Left            =   3680
            Sorted          =   -1  'True
            TabIndex        =   25
            Top             =   3150
            Width           =   3000
         End
         Begin VB.PictureBox CmdLocalOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCartRelDoc.frx":1406
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   24
            ToolTipText     =   "Filtrar"
            Top             =   3810
            Width           =   300
         End
         Begin VB.PictureBox CmdLocalNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCartRelDoc.frx":15D0
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   23
            ToolTipText     =   "Remover Todos da Seleção"
            Top             =   3510
            Width           =   300
         End
         Begin VB.PictureBox CmdLocalTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCartRelDoc.frx":179A
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   22
            ToolTipText     =   "Selecionar Todos"
            Top             =   3210
            Width           =   300
         End
         Begin VB.ListBox ListaEmpresaSelecionado 
            BackColor       =   &H00E3FDFB&
            Height          =   1110
            Left            =   3680
            Sorted          =   -1  'True
            TabIndex        =   10
            Top             =   350
            Width           =   3000
         End
         Begin VB.ListBox ListaEmpresa 
            BackColor       =   &H00E3FDFB&
            Height          =   1110
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   5
            Top             =   350
            Width           =   3000
         End
         Begin VB.PictureBox CmdEmpresaOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCartRelDoc.frx":1964
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   8
            ToolTipText     =   "Filtrar"
            Top             =   960
            Width           =   300
         End
         Begin VB.PictureBox CmdEmpresaNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCartRelDoc.frx":1B2E
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   7
            ToolTipText     =   "RemoverTodos da Seleção"
            Top             =   660
            Width           =   300
         End
         Begin VB.PictureBox CmdEmpresaTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCartRelDoc.frx":1CF8
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   6
            ToolTipText     =   "Selecionar Todos"
            Top             =   360
            Width           =   300
         End
         Begin VB.PictureBox CmdEspecieTodos 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCartRelDoc.frx":1EC2
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   13
            ToolTipText     =   "Selecionar Todos"
            Top             =   1830
            Width           =   300
         End
         Begin VB.PictureBox CmdEspecieNenhum 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCartRelDoc.frx":208C
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   14
            ToolTipText     =   "Remover Todos da Seleção"
            Top             =   2130
            Width           =   300
         End
         Begin VB.PictureBox CmdEspecieOk 
            BackColor       =   &H8000000D&
            BorderStyle     =   0  'None
            FillStyle       =   0  'Solid
            Height          =   300
            Left            =   3240
            Picture         =   "FrmCartRelDoc.frx":2256
            ScaleHeight     =   300
            ScaleWidth      =   300
            TabIndex        =   15
            ToolTipText     =   "Filtrar"
            Top             =   2430
            Width           =   300
         End
         Begin VB.ListBox ListaEspecieSelecionado 
            BackColor       =   &H00E3FDFB&
            Height          =   1110
            Left            =   3680
            Sorted          =   -1  'True
            TabIndex        =   17
            Top             =   1785
            Width           =   3000
         End
         Begin VB.ListBox ListaEspecie 
            BackColor       =   &H00E3FDFB&
            Height          =   1110
            Left            =   100
            Sorted          =   -1  'True
            TabIndex        =   12
            Top             =   1785
            Width           =   3000
         End
         Begin VB.Label Label5 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "ASSOCIADO"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   135
            TabIndex        =   35
            Top             =   4305
            Width           =   3000
         End
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3705
            TabIndex        =   34
            Top             =   4305
            Width           =   3000
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "LOCAL"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   105
            TabIndex        =   28
            Top             =   2940
            Width           =   3000
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3675
            TabIndex        =   27
            Top             =   2940
            Width           =   3000
         End
         Begin VB.Label Label11 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADAS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3680
            TabIndex        =   9
            Top             =   120
            Width           =   3000
         End
         Begin VB.Label Label10 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESA"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   100
            TabIndex        =   4
            Top             =   120
            Width           =   3000
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "SELECIONADOS"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3675
            TabIndex        =   16
            Top             =   1575
            Width           =   3000
         End
         Begin VB.Label Label12 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "ESPÉCIE"
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   105
            TabIndex        =   11
            Top             =   1575
            Width           =   3000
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
            Left            =   100
            TabIndex        =   18
            Top             =   5760
            Width           =   6615
         End
      End
      Begin Threed.SSFrame FraData 
         Height          =   1395
         Left            =   120
         TabIndex        =   36
         Top             =   3735
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   2469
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
         Begin VB.TextBox TxtEmiIni 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   43
            Top             =   150
            Width           =   1400
         End
         Begin VB.TextBox TxtEmiFin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   42
            Top             =   150
            Width           =   1400
         End
         Begin VB.TextBox TxtVenFin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   41
            Top             =   450
            Width           =   1400
         End
         Begin VB.TextBox TxtVenIni 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   40
            Top             =   450
            Width           =   1400
         End
         Begin VB.TextBox TxtPgtIni 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   1200
            MaxLength       =   10
            TabIndex        =   39
            Top             =   750
            Width           =   1400
         End
         Begin VB.TextBox TxtPgtFin 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   38
            Top             =   750
            Width           =   1400
         End
         Begin VB.TextBox TxtApos 
            Alignment       =   2  'Center
            Height          =   285
            Left            =   2900
            MaxLength       =   10
            TabIndex        =   37
            Top             =   1050
            Width           =   1400
         End
         Begin VB.Label Label9 
            AutoSize        =   -1  'True
            Caption         =   "Emissão :"
            Height          =   210
            Left            =   105
            TabIndex        =   50
            Top             =   150
            Width           =   690
         End
         Begin VB.Label Label8 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2700
            TabIndex        =   49
            Top             =   150
            Width           =   120
         End
         Begin VB.Label Label7 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2700
            TabIndex        =   48
            Top             =   450
            Width           =   120
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "Vencimento :"
            Height          =   210
            Left            =   105
            TabIndex        =   47
            Top             =   450
            Width           =   945
         End
         Begin VB.Label LblPgto 
            AutoSize        =   -1  'True
            Caption         =   "Pagamento :"
            Height          =   210
            Left            =   105
            TabIndex        =   46
            Top             =   750
            Width           =   885
         End
         Begin VB.Label LblPgtoA 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   210
            Left            =   2700
            TabIndex        =   45
            Top             =   750
            Width           =   120
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            Caption         =   "Desconsiderar pagamentos após  :"
            Height          =   210
            Left            =   105
            TabIndex        =   44
            Top             =   1050
            Width           =   2535
         End
      End
      Begin Threed.SSFrame SSFrame1 
         Height          =   465
         Left            =   120
         TabIndex        =   51
         Top             =   3270
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7761
         _ExtentY        =   820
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
         Begin Threed.SSOption OptAberto 
            Height          =   225
            Left            =   120
            TabIndex        =   52
            Top             =   180
            Width           =   855
            _Version        =   65536
            _ExtentX        =   1508
            _ExtentY        =   397
            _StockProps     =   78
            Caption         =   "Aberto"
            ForeColor       =   192
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Font3D          =   1
         End
         Begin Threed.SSOption OptBaixado 
            Height          =   225
            Left            =   1560
            TabIndex        =   53
            Top             =   180
            Width           =   1125
            _Version        =   65536
            _ExtentX        =   1984
            _ExtentY        =   397
            _StockProps     =   78
            Caption         =   "Baixado"
            ForeColor       =   32768
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Font3D          =   1
         End
         Begin Threed.SSOption OptGeral 
            Height          =   225
            Left            =   3390
            TabIndex        =   54
            Top             =   180
            Width           =   705
            _Version        =   65536
            _ExtentX        =   1235
            _ExtentY        =   397
            _StockProps     =   78
            Caption         =   "Geral"
            ForeColor       =   8388608
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Value           =   -1  'True
            Font3D          =   1
         End
      End
   End
End
Attribute VB_Name = "FrmCartRelDoc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
'****************************************************************************************************************************
Dim SqlLdrBuf As Integer
Dim SqlLdrCpo As String
Dim SqlLdrCol As Integer
'****************************************************************************************************************************
Dim MesAnoBase
Dim MesAnoBasePgto
'****************************************************************************************************************************
Dim Titulo As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    Me.Show
    '****************************************************************************************************************************
    Relatorios
    '****************************************************************************************************************************
    Titulo = Me.Caption
    On Error Resume Next
    ListaRelatorio.ListIndex = 0
    '****************************************************************************************************************************
    If EmpresaFixa <> 0 Then
        ListaEmpresa.Enabled = False
        ListaEmpresaSelecionado.Enabled = False
        CmdEmpresaTodos.Enabled = False
        CmdEmpresaNenhum.Enabled = False
    End If
   '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    TxtEmiIni = "01/01/2000"
    TxtEmiFin = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    '****************************************************************************************************************************
    TxtVenIni = "01/01/2000"
    TxtVenFin = "31/12/2099"
    '****************************************************************************************************************************
    TxtPgtIni = "01/01/2000"
    TxtPgtFin = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    '****************************************************************************************************************************
    TxtApos = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    '****************************************************************************************************************************
    CalcMesAno
    '****************************************************************************************************************************
    TxtEmiIni.SetFocus
    Screen.MousePointer = 0
End Sub
Private Sub FraRelatorio_DblClick()
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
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
'*********************************************************************************************************************************
'************************************************** Filtrar **********************************************************************
'*********************************************************************************************************************************
Private Sub CmdFiltro_Click()
    If ListaRelatorio.ListIndex < 0 Then
    '   MsgBox "Selecione um Relatório ...", vbInformation, "Atenção !!!"
    '   ListaRelatorio.SetFocus
    '   Exit Sub
    End If
   '****************************************************************************************************************************
    LimpaLista ("Geral")
    '****************************************************************************************************************************
    CarregaEmpresa
   '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub

'*********************************************************************************************************************************
'************************************************** EMPRESA **********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaEmpresa()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,Fantasia " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadEmpresa " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo IN (SELECT Empresa FROM CartDocumento " + Chr(13)
    SQL = SQL + "            WHERE " + Chr(13)
    SQL = SQL + "            Emissao BETWEEN " + MSqlDat(TxtEmiIni) + " AND " + MSqlDat(TxtEmiFin) + Chr(13)
    SQL = SQL + "            AND " + Chr(13)
    SQL = SQL + "            Vencimento BETWEEN " + MSqlDat(TxtVenIni) + " AND " + MSqlDat(TxtVenFin) + Chr(13)
    If OptAberto.Value = True Then
       SQL = SQL + "               AND (" + Chr(13)
       SQL = SQL + "                    Pagamento IS NULL" + Chr(13)
       SQL = SQL + "                    OR " + Chr(13)
       SQL = SQL + "                    Pagamento > " + MSqlDat(TxtApos) + Chr(13)
       SQL = SQL + "                   )" + Chr(13)
    End If
    If OptBaixado.Value = True Then
       SQL = SQL + "               AND (" + Chr(13)
       SQL = SQL + "                    Pagamento BETWEEN " + MSqlDat(TxtPgtIni) + " AND " + MSqlDat(TxtPgtFin)
       SQL = SQL + "                   )" + Chr(13)
    End If
    SQL = SQL + "           )" + Chr(13)
    SQL = SQL + " GROUP BY Codigo,Fantasia"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaEmpresa.AddItem (TblCons("Codigo") + " " + Left(TblCons("Fantasia") + Space(30), 30))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaEmpresa_DblClick()
    Lista = ListaEmpresa
    If Lista = "" Then Exit Sub
    ListaEmpresa.RemoveItem (ListaEmpresa.ListIndex)
    ListaEmpresaSelecionado.AddItem (Lista)
    ListaEmpresa.SetFocus
    '****************************************************************************************************************************
    ListaEspecie.Clear
    ListaEspecieSelecionado.Clear
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaEmpresaSelecionado_DblClick()
    Lista = ListaEmpresaSelecionado
    If Lista = "" Then Exit Sub
    ListaEmpresa.AddItem (Lista)
    ListaEmpresaSelecionado.RemoveItem (ListaEmpresaSelecionado.ListIndex)
    ListaEmpresaSelecionado.SetFocus
    '****************************************************************************************************************************
    ListaEspecie.Clear
    ListaEspecieSelecionado.Clear
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaEmpresa_Click()
    LblDisp = ListaEmpresa
    '****************************************************************************************************************************
    LimpaLista ("Empresa")
    '****************************************************************************************************************************
End Sub
Private Sub ListaEmpresaSelecionado_Click()
    LblDisp = ListaEmpresaSelecionado
    '****************************************************************************************************************************
    LimpaLista ("Empresa")
    '****************************************************************************************************************************
End Sub
Private Sub CmdEmpresaTodos_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaEmpresa.ListCount - 1
        ListaEmpresaSelecionado.AddItem (ListaEmpresa.List(A))
    Next A
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("Empresa")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdEmpresaNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
        ListaEmpresa.AddItem (ListaEmpresaSelecionado.List(A))
    Next A
    ListaEmpresaSelecionado.Clear
    ListaEmpresa.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("Empresa")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdEmpresaOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaEmpresaSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos um Empresa ...", vbInformation, "Atenção ! ! !"
        ListaEmpresa.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FiltroEmpresaTmp"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".FiltroEmpresaTmp" + Chr(13)
    SQL = SQL + " (Empresa   VARCHAR2(2))"
    AbreTabela.SqlSELECT (SQL)
    SqlLdrBuf = 1
    '****************************************************************************************************************************
    Call SqlLdrCtl(UsuarioOracle, "FiltroEmpresaTmp", "C:\LINNER\Control.Txt", SqlLdrBuf, True)
    '****************************************************************************************************************************
    For A = 0 To ListaEmpresaSelecionado.ListCount - 1
       Print #SqlLdrBuf, Left(ListaEmpresaSelecionado.List(A), 2)
    Next A
    '****************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("C:\LINNER\Control.Txt")
    '********************************************************************************************************************
    '******************************************************************************************************************
    SQL = " CREATE INDEX IX_Empresa ON " + UsuarioOracle + ".FiltroEmpresaTmp (Empresa) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    LimpaLista ("Empresa")
    '****************************************************************************************************************************
    CarregaEspecie
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** Especie ***********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaEspecie()
    Screen.MousePointer = vbHourglass
     '****************************************************************************************************************************
    SQL = " SELECT Codigo,Nome " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CobDocTipo" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo IN (SELECT Especie FROM CartDocumento " + Chr(13)
    SQL = SQL + "            WHERE " + Chr(13)
    SQL = SQL + "            Emissao BETWEEN " + MSqlDat(TxtEmiIni) + " AND " + MSqlDat(TxtEmiFin) + Chr(13)
    SQL = SQL + "            AND " + Chr(13)
    SQL = SQL + "            Vencimento BETWEEN " + MSqlDat(TxtVenIni) + " AND " + MSqlDat(TxtVenFin) + Chr(13)
    SQL = SQL + "            AND " + Chr(13)
    SQL = SQL + "            Empresa IN (SELECT Empresa FROM " + UsuarioOracle + ".FiltroEmpresaTmp" + ")" + Chr(13)
    If OptAberto.Value = True Then
       SQL = SQL + "               AND (" + Chr(13)
       SQL = SQL + "                    Pagamento IS NULL" + Chr(13)
       SQL = SQL + "                    OR " + Chr(13)
       SQL = SQL + "                    Pagamento > " + MSqlDat(TxtApos) + Chr(13)
       SQL = SQL + "                   )" + Chr(13)
    End If
    If OptBaixado.Value = True Then
       SQL = SQL + "               AND (" + Chr(13)
       SQL = SQL + "                    Pagamento BETWEEN " + MSqlDat(TxtPgtIni) + " AND " + MSqlDat(TxtPgtFin)
       SQL = SQL + "                   )" + Chr(13)
    End If
    SQL = SQL + "           )" + Chr(13)
    SQL = SQL + " GROUP BY Codigo,Nome"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaEspecie.AddItem (TblCons("Codigo") + " " + Left(TblCons("Nome") + Space(30), 30))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaEspecie_DblClick()
    Lista = ListaEspecie
    If Lista = "" Then Exit Sub
    ListaEspecie.RemoveItem (ListaEspecie.ListIndex)
    ListaEspecieSelecionado.AddItem (Lista)
    ListaEspecie.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaEspecieSelecionado_DblClick()
    Lista = ListaEspecieSelecionado
    If Lista = "" Then Exit Sub
    ListaEspecie.AddItem (Lista)
    ListaEspecieSelecionado.RemoveItem (ListaEspecieSelecionado.ListIndex)
    ListaEspecieSelecionado.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub ListaEspecie_Click()
    LblDisp = ListaEspecie
    '****************************************************************************************************************************
    LimpaLista ("Especie")
    '****************************************************************************************************************************
End Sub
Private Sub ListaEspecieSelecionado_Click()
    LblDisp = ListaEspecieSelecionado
    '****************************************************************************************************************************
    LimpaLista ("Especie")
    '****************************************************************************************************************************
End Sub
Private Sub CmdEspecieTodos_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaEspecie.ListCount - 1
        ListaEspecieSelecionado.AddItem (ListaEspecie.List(A))
    Next A
    ListaEspecie.Clear
    ListaEspecieSelecionado.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("Especie")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdEspecieNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaEspecieSelecionado.ListCount - 1
        ListaEspecie.AddItem (ListaEspecieSelecionado.List(A))
    Next A
    ListaEspecieSelecionado.Clear
    ListaEspecie.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("Especie")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdEspecieOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaEspecieSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Especie ...", vbInformation, "Atenção ! ! !"
        ListaEspecie.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FiltroEspecieTmp"
    AbreTabela.SqlSELECT (SQL)
    SQL = "CREATE TABLE " + UsuarioOracle + ".FiltroEspecieTmp" + Chr(13)
    SQL = SQL + " (Especie   VARCHAR2(2))"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SqlLdrBuf = 1: Call SqlLdrCtl(UsuarioOracle, "FiltroEspecieTmp", "C:\LINNER\Control.Txt", SqlLdrBuf, True)
    '****************************************************************************************************************************
    For A = 0 To ListaEspecieSelecionado.ListCount - 1
       Print #SqlLdrBuf, Left(ListaEspecieSelecionado.List(A), 2)
    Next A
    '****************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("C:\LINNER\Control.Txt")
    '********************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Especie ON " + UsuarioOracle + ".FiltroEspecieTmp (Especie) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    LimpaLista ("Especie")
    '****************************************************************************************************************************
    CarregaLocal
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** Local ************************************************************************
'*********************************************************************************************************************************
Private Sub CarregaLocal()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,Nome " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadLocCobranca" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo IN (SELECT Local FROM CartDocumento " + Chr(13)
    SQL = SQL + "            WHERE " + Chr(13)
    SQL = SQL + "            Emissao BETWEEN " + MSqlDat(TxtEmiIni) + " AND " + MSqlDat(TxtEmiFin) + Chr(13)
    SQL = SQL + "            AND " + Chr(13)
    SQL = SQL + "            Vencimento BETWEEN " + MSqlDat(TxtVenIni) + " AND " + MSqlDat(TxtVenFin) + Chr(13)
    SQL = SQL + "            AND " + Chr(13)
    SQL = SQL + "            Empresa IN (SELECT Empresa FROM " + UsuarioOracle + ".FiltroEmpresaTmp" + ")" + Chr(13)
    SQL = SQL + "            AND " + Chr(13)
    SQL = SQL + "            Especie IN (SELECT Especie FROM " + UsuarioOracle + ".FiltroEspecieTmp" + ")" + Chr(13)
    If OptAberto.Value = True Then
       SQL = SQL + "               AND (" + Chr(13)
       SQL = SQL + "                    Pagamento IS NULL" + Chr(13)
       SQL = SQL + "                    OR " + Chr(13)
       SQL = SQL + "                    Pagamento > " + MSqlDat(TxtApos) + Chr(13)
       SQL = SQL + "                   )" + Chr(13)
    End If
    If OptBaixado.Value = True Then
       SQL = SQL + "               AND (" + Chr(13)
       SQL = SQL + "                    Pagamento BETWEEN " + MSqlDat(TxtPgtIni) + " AND " + MSqlDat(TxtPgtFin)
       SQL = SQL + "                   )" + Chr(13)
    End If
    SQL = SQL + "           )" + Chr(13)
    SQL = SQL + " GROUP BY Codigo,Nome"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaLocal.AddItem (TblCons("Codigo") + " " + Left(TblCons("Nome") + Space(30), 30))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaLocal_DblClick()
    Lista = ListaLocal
    If Lista = "" Then Exit Sub
    ListaLocal.RemoveItem (ListaLocal.ListIndex)
    ListaLocalSelecionado.AddItem (Lista)
    ListaLocal.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    LimpaLista ("Local")
    '****************************************************************************************************************************
End Sub
Private Sub ListaLocalSelecionado_DblClick()
    Lista = ListaLocalSelecionado
    If Lista = "" Then Exit Sub
    ListaLocal.AddItem (Lista)
    ListaLocalSelecionado.RemoveItem (ListaLocalSelecionado.ListIndex)
    ListaLocalSelecionado.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    LimpaLista ("Local")
    '****************************************************************************************************************************
End Sub
Private Sub ListaLocal_Click()
    LblDisp = ListaLocal
    '****************************************************************************************************************************
    LimpaLista ("Local")
    '****************************************************************************************************************************
End Sub
Private Sub ListaLocalSelecionado_Click()
    LblDisp = ListaLocalSelecionado
    '****************************************************************************************************************************
    LimpaLista ("Local")
    '****************************************************************************************************************************
End Sub
Private Sub CmdLocalTodos_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaLocal.ListCount - 1
        ListaLocalSelecionado.AddItem (ListaLocal.List(A))
    Next A
    ListaLocal.Clear
    ListaLocalSelecionado.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("Local")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdLocalNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaLocalSelecionado.ListCount - 1
        ListaLocal.AddItem (ListaLocalSelecionado.List(A))
    Next A
    ListaLocalSelecionado.Clear
    ListaLocal.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("Local")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdLocalOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaLocalSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Local ...", vbInformation, "Atenção ! ! !"
        ListaLocal.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FiltroLocalTmp"
    AbreTabela.SqlSELECT (SQL)
    SQL = "CREATE TABLE " + UsuarioOracle + ".FiltroLocalTmp" + Chr(13)
    SQL = SQL + " (Local   VARCHAR2(2))"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SqlLdrBuf = 1: Call SqlLdrCtl(UsuarioOracle, "FiltroLocalTmp", "C:\LINNER\Control.Txt", SqlLdrBuf, True)
    '****************************************************************************************************************************
    For A = 0 To ListaLocalSelecionado.ListCount - 1
       Print #SqlLdrBuf, Left(ListaLocalSelecionado.List(A), 2)
    Next A
    '****************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("C:\LINNER\Control.Txt")
    '********************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Local ON " + UsuarioOracle + ".FiltroLocalTmp (Local) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    LimpaLista ("Local")
    '****************************************************************************************************************************
    CarregaAssociado
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** Associado *********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaAssociado()
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,Nome " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadAssociado" + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo IN (SELECT Associado FROM CartDocumento " + Chr(13)
    SQL = SQL + "            WHERE " + Chr(13)
    SQL = SQL + "            Emissao BETWEEN " + MSqlDat(TxtEmiIni) + " AND " + MSqlDat(TxtEmiFin) + Chr(13)
    SQL = SQL + "            AND " + Chr(13)
    SQL = SQL + "            Vencimento BETWEEN " + MSqlDat(TxtVenIni) + " AND " + MSqlDat(TxtVenFin) + Chr(13)
    SQL = SQL + "            AND " + Chr(13)
    SQL = SQL + "            Empresa IN (SELECT Empresa FROM " + UsuarioOracle + ".FiltroEmpresaTmp" + ")" + Chr(13)
    SQL = SQL + "            AND " + Chr(13)
    SQL = SQL + "            Especie IN (SELECT Especie FROM " + UsuarioOracle + ".FiltroEspecieTmp" + ")" + Chr(13)
    SQL = SQL + "            AND " + Chr(13)
    SQL = SQL + "            Local IN (SELECT Local FROM " + UsuarioOracle + ".FiltroLocalTmp" + ")" + Chr(13)
    If OptAberto.Value = True Then
       SQL = SQL + "               AND (" + Chr(13)
       SQL = SQL + "                    Pagamento IS NULL" + Chr(13)
       SQL = SQL + "                    OR " + Chr(13)
       SQL = SQL + "                    Pagamento > " + MSqlDat(TxtApos) + Chr(13)
       SQL = SQL + "                   )" + Chr(13)
    End If
    If OptBaixado.Value = True Then
       SQL = SQL + "               AND (" + Chr(13)
       SQL = SQL + "                    Pagamento BETWEEN " + MSqlDat(TxtPgtIni) + " AND " + MSqlDat(TxtPgtFin)
       SQL = SQL + "                   )" + Chr(13)
    End If
    SQL = SQL + "           )" + Chr(13)
    SQL = SQL + " GROUP BY Codigo,Nome"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            ListaAssociado.AddItem (Left(TblCons("Nome") + Space(100), 100) + " " + TblCons("Codigo"))
            TblCons.MoveNext
        Wend
    End If
    Set TblCons = Nothing
    Screen.MousePointer = 0
End Sub
Private Sub ListaAssociado_DblClick()
    Lista = ListaAssociado
    If Lista = "" Then Exit Sub
    ListaAssociado.RemoveItem (ListaAssociado.ListIndex)
    ListaAssociadoSelecionado.AddItem (Lista)
    ListaAssociado.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    LimpaLista ("Associado")
    '****************************************************************************************************************************
End Sub
Private Sub ListaAssociadoSelecionado_DblClick()
    Lista = ListaAssociadoSelecionado
    If Lista = "" Then Exit Sub
    ListaAssociado.AddItem (Lista)
    ListaAssociadoSelecionado.RemoveItem (ListaAssociadoSelecionado.ListIndex)
    ListaAssociadoSelecionado.SetFocus
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
    LimpaLista ("Associado")
    '****************************************************************************************************************************
End Sub
Private Sub ListaAssociado_Click()
    LblDisp = ListaAssociado
    '****************************************************************************************************************************
    LimpaLista ("Associado")
    '****************************************************************************************************************************
End Sub
Private Sub ListaAssociadoSelecionado_Click()
    LblDisp = ListaAssociadoSelecionado
    '****************************************************************************************************************************
    LimpaLista ("Associado")
    '****************************************************************************************************************************
End Sub
Private Sub CmdAssociadoTodos_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaAssociado.ListCount - 1
        ListaAssociadoSelecionado.AddItem (ListaAssociado.List(A))
    Next A
    ListaAssociado.Clear
    ListaAssociadoSelecionado.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("Associado")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdAssociadoNenhum_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    For A = 0 To ListaAssociadoSelecionado.ListCount - 1
        ListaAssociado.AddItem (ListaAssociadoSelecionado.List(A))
    Next A
    ListaAssociadoSelecionado.Clear
    ListaAssociado.SetFocus
    '****************************************************************************************************************************
    LimpaLista ("Associado")
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    '****************************************************************************************************************************
End Sub
Private Sub CmdAssociadoOk_Click()
    LblDisp = ""
    '****************************************************************************************************************************
    If ListaAssociadoSelecionado.ListCount = 0 Then
        MsgBox "Selecione pelo menos uma Associado ...", vbInformation, "Atenção ! ! !"
        ListaAssociado.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".FiltroAssociadoTmp"
    AbreTabela.SqlSELECT (SQL)
    SQL = "CREATE TABLE " + UsuarioOracle + ".FiltroAssociadoTmp" + Chr(13)
    SQL = SQL + " (Associado   VARCHAR2(4))"
    AbreTabela.SqlSELECT (SQL)
    '******************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    SqlLdrBuf = 1: Call SqlLdrCtl(UsuarioOracle, "FiltroAssociadoTmp", "C:\LINNER\Control.Txt", SqlLdrBuf, True)
    '****************************************************************************************************************************
    For A = 0 To ListaAssociadoSelecionado.ListCount - 1
       Print #SqlLdrBuf, Right(ListaAssociadoSelecionado.List(A), 4)
    Next A
    '****************************************************************************************************************************
    Close SqlLdrBuf
    Call SqlLdrExe("C:\LINNER\Control.Txt")
    '********************************************************************************************************************
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Associado ON " + UsuarioOracle + ".FiltroAssociadoTmp (Associado) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    CarregaRelatorio
    CmdImpOK.Enabled = True
    '****************************************************************************************************************************
End Sub
'*********************************************************************************************************************************
'************************************************** Relatorio ********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaRelatorio()
    '****************************************************************************************************************************
    Titulo = Me.Caption
    Me.Caption = "Limpando a Tabela ..."
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".CartDocumentoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + UsuarioOracle + ".WorkEmpObs"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + UsuarioOracle + ".WorkEmpObs"
    SQL = SQL + " ("
    SQL = SQL + " EMPRESA    VARCHAR2(2),"
    SQL = SQL + " PERIODO    VARCHAR2(128),"
    SQL = SQL + " VENCIMENTO VARCHAR2(128),"
    SQL = SQL + " PAGAMENTO  VARCHAR2(128),"
    SQL = SQL + " PAGOATE    VARCHAR2(128))"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    For A = 1 To 99
        '************************************************************************************************************************
        SQL = "INSERT INTO " + UsuarioOracle + ".WorkEmpObs" + Chr(13)
        SQL = SQL + " (EMPRESA,PERIODO,VENCIMENTO,PAGAMENTO,PAGOATE)" + Chr(13)
        SQL = SQL + " VALUES (" + Chr(13)
        SQL = SQL + AspTip + Right("00" + CStr(A), 2) + AspTip + "," + Chr(13)
        SQL = SQL + AspTip + "PERÍODO    : " + TxtEmiIni + " A " + TxtEmiFin + AspTip + "," + Chr(13)
        SQL = SQL + AspTip + "VENCIMENTO : " + TxtVenIni + " A " + TxtVenFin + AspTip + "," + Chr(13)
        SQL = SQL + AspTip + "PAGAMENTO  : " + TxtPgtIni + " A " + TxtPgtFin + AspTip + "," + Chr(13)
        SQL = SQL + AspTip + "PAGOATE    : " + TxtApos + AspTip + ")"
        AbreTabela.SqlSELECT (SQL)
        '************************************************************************************************************************
    Next A
    '****************************************************************************************************************************
    Me.Caption = "Carregando Registros ..."
    '****************************************************************************************************************************
    SQL = "CREATE TABLE " + UsuarioOracle + ".CartDocumentoRel " + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT * FROM CartDocumento " + Chr(13)
    SQL = SQL + "            WHERE " + Chr(13)
    SQL = SQL + "            Emissao BETWEEN " + MSqlDat(TxtEmiIni) + " AND " + MSqlDat(TxtEmiFin) + Chr(13)
    SQL = SQL + "            AND " + Chr(13)
    SQL = SQL + "            Vencimento BETWEEN " + MSqlDat(TxtVenIni) + " AND " + MSqlDat(TxtVenFin) + Chr(13)
    SQL = SQL + "            AND " + Chr(13)
    SQL = SQL + "            Empresa IN (SELECT Empresa FROM " + UsuarioOracle + ".FiltroEmpresaTmp" + ")" + Chr(13)
    SQL = SQL + "            AND " + Chr(13)
    SQL = SQL + "            Especie IN (SELECT Especie FROM " + UsuarioOracle + ".FiltroEspecieTmp" + ")" + Chr(13)
    SQL = SQL + "            AND " + Chr(13)
    SQL = SQL + "            Local IN (SELECT Local FROM " + UsuarioOracle + ".FiltroLocalTmp" + ")" + Chr(13)
    SQL = SQL + "            AND " + Chr(13)
    SQL = SQL + "            Associado IN (SELECT Associado FROM " + UsuarioOracle + ".FiltroAssociadoTmp" + ")" + Chr(13)
    If OptAberto.Value = True Then
       SQL = SQL + "               AND (" + Chr(13)
       SQL = SQL + "                    Pagamento IS NULL" + Chr(13)
       SQL = SQL + "                    OR " + Chr(13)
       SQL = SQL + "                    Pagamento > " + MSqlDat(TxtApos) + Chr(13)
       SQL = SQL + "                   )" + Chr(13)
    End If
    If OptBaixado.Value = True Then
       SQL = SQL + "               AND (" + Chr(13)
       SQL = SQL + "                    Pagamento BETWEEN " + MSqlDat(TxtPgtIni) + " AND " + MSqlDat(TxtPgtFin)
       SQL = SQL + "                   )" + Chr(13)
    End If
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE INDEX Registro ON " + UsuarioOracle + ".CartDocumentoRel (Registro) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = "Desconsiderando Pagamentos..."
    '****************************************************************************************************************************
    SQL = "UPDATE  " + UsuarioOracle + ".CartDocumentoRel SET" + Chr(13)
    SQL = SQL + " Pagamento = Null ," + Chr(13)
    SQL = SQL + " ValorPago  = " + MSqlStr("0") + " ," + Chr(13)
    SQL = SQL + " ValorJuros = " + MSqlStr("0") + " ," + Chr(13)
    SQL = SQL + " ValorDescontos = " + MSqlStr("0") + "  " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    MascTip = "##/##/####": MascCpo = TxtApos: Mascara: DataApos = MascRetSql
    SQL = SQL + " Pagamento > " + MascRetSql
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Me.Caption = Titulo
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub CmdImpOK_Click()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    LblDisp = ""
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio..."
    '****************************************************************************************************************************
    Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '*******************************************************'
    Imprimir.ReportFileName = CaminhoRelatorio + Replace(UCase(Mid(ListaRelatorio.List(ListaRelatorio.ListIndex), 41)), UCase(".Rpt"), "") + ".Rpt"
    '*************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '*************************************************************************************
    Imprimir.Action = 1
    Me.Caption = Titulo
    Screen.MousePointer = 0
End Sub
Private Sub OptAberto_Click(Value As Integer)
    LblPgto.Visible = False
    LblPgtoA.Visible = False
    TxtPgtIni.Visible = False
    TxtPgtFin.Visible = False
    LimpaLista ("Geral")
End Sub
Private Sub OptBaixado_Click(Value As Integer)
    LblPgto.Visible = True
    LblPgtoA.Visible = True
    TxtPgtIni.Visible = True
    TxtPgtFin.Visible = True
    LimpaLista ("Geral")
End Sub
Private Sub OptGeral_Click(Value As Integer)
   LblPgto.Visible = False
   LblPgtoA.Visible = False
   TxtPgtIni.Visible = False
   TxtPgtFin.Visible = False
   LimpaLista ("Geral")
End Sub
Function LimpaLista(ByVal Lista As String)
    If UCase(Lista) = UCase("Associado") Then Exit Function
    ListaAssociado.Clear
    ListaAssociadoSelecionado.Clear
    If UCase(Lista) = UCase("Local") Then Exit Function
    ListaLocal.Clear
    ListaLocalSelecionado.Clear
    If UCase(Lista) = UCase("Especie") Then Exit Function
    ListaEspecie.Clear
    ListaEspecieSelecionado.Clear
    If UCase(Lista) = UCase("Empresa") Then Exit Function
    ListaEmpresa.Clear
    ListaEmpresaSelecionado.Clear
End Function
Private Sub TxtEmiIni_GotFocus()
    TxtEmiIni.SelStart = 0
    TxtEmiIni.SelLength = Len(TxtEmiIni)
End Sub
Private Sub TxtEmiIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmiIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtEmiIni_LostFocus()
     TxtEmiIni = PFormat(TxtEmiIni, "##/##/####")
    CalcMesAno
End Sub
Private Sub TxtEmiFin_GotFocus()
    TxtEmiFin.SelStart = 0
    TxtEmiFin.SelLength = Len(TxtEmiFin)
End Sub
Private Sub TxtEmiFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtEmiFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtEmiFin_LostFocus()
    TxtEmiFin = PFormat(TxtEmiFin, "##/##/####")
    CalcMesAno
End Sub
Private Sub TxtVenIni_GotFocus()
    TxtVenIni.SelStart = 0
    TxtVenIni.SelLength = Len(TxtVenIni)
End Sub
Private Sub TxtVenIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVenIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtVenIni_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtVenIni: Mascara: TxtVenIni = MascRet
    CalcMesAno
End Sub
Private Sub TxtVenFin_GotFocus()
    TxtVenFin.SelStart = 0
    TxtVenFin.SelLength = Len(TxtVenFin)
End Sub
Private Sub TxtVenFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtVenFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtVenFin_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtVenFin: Mascara: TxtVenFin = MascRet
    CalcMesAno
End Sub
Private Sub TxtPgtIni_GotFocus()
    TxtPgtIni.SelStart = 0
    TxtPgtIni.SelLength = Len(TxtPgtIni)
End Sub
Private Sub TxtPgtIni_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPgtIni_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtPgtIni_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtPgtIni: Mascara: TxtPgtIni = MascRet
End Sub
Private Sub TxtPgtFin_GotFocus()
    TxtPgtFin.SelStart = 0
    TxtPgtFin.SelLength = Len(TxtPgtFin)
End Sub
Private Sub TxtPgtFin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtPgtFin_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtPgtFin_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtPgtFin: Mascara: TxtPgtFin = MascRet
End Sub
Private Sub TxtApos_GotFocus()
    TxtApos.SelStart = 0
    TxtApos.SelLength = Len(TxtApos)
End Sub
Private Sub TxtApos_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtApos_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
    If KeyAscii = 27 Then
       CmdImpCancel.SetFocus
       Exit Sub
    End If
    If Chr(KeyAscii) = "/" Then Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then
         KeyAscii = 0
    End If
End Sub
Private Sub TxtApos_LostFocus()
    MascTip = "##/##/####": MascCpo = TxtApos: Mascara: TxtApos = MascRet
End Sub
Private Sub CalcMesAno()
    MesAnoBase = ""
    Mes = Mid(TxtEmiIni, 4, 2)
    Ano = Mid(TxtEmiIni, 7, 4)
100
    MesAno = MFormat(Mes, "##") + "/" + MFormat(Ano, "####")
    MesAnoBase = MesAnoBase + MSqlStr(MesAno)
    If MesAno <> Mid(TxtEmiFin, 4) Then
       Mes = Mes + 1
       If Mes = 13 Then Mes = 1: Ano = Ano + 1
       MesAnoBase = MesAnoBase + ","
       GoTo 100
    End If
    '****************************************************************************************************************************
    MesAnoBase = ""
    Mes = Mid(TxtVenIni, 4, 2)
    Ano = Mid(TxtVenIni, 7, 4)
200
    MesAno = MFormat(Mes, "##") + "/" + MFormat(Ano, "####")
    MesAnoBase = MesAnoBase + MSqlStr(MesAno)
    If MesAno <> Mid(TxtVenFin, 4) Then
       Mes = Mes + 1
       If Mes = 13 Then Mes = 1: Ano = Ano + 1
       MesAnoBase = MesAnoBase + ","
       GoTo 200
    End If
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
