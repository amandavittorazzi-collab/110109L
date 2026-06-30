VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Begin VB.Form FrmCafCalculoCancelar 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cancelamento do Calculo ..."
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
   Icon            =   "FrmCafCalculoCancelar.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   11505
   Begin Threed.SSFrame FraImprimir 
      Height          =   6345
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   11415
      _Version        =   65536
      _ExtentX        =   20135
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
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Cancelar"
         Height          =   900
         Left            =   6570
         Picture         =   "FrmCafCalculoCancelar.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   5000
         Width           =   4000
      End
      Begin VB.CommandButton CmdOK 
         Caption         =   "&Cancelar"
         Height          =   900
         Left            =   780
         Picture         =   "FrmCafCalculoCancelar.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   5000
         Width           =   4000
      End
      Begin Threed.SSFrame FraCod 
         Height          =   4515
         Left            =   660
         TabIndex        =   1
         Top             =   270
         Width           =   10005
         _Version        =   65536
         _ExtentX        =   17648
         _ExtentY        =   7964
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
         Begin VB.ListBox ListaEmpresa 
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   178
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   900
            Left            =   3570
            Sorted          =   -1  'True
            TabIndex        =   6
            Top             =   3060
            Width           =   3000
         End
         Begin MSComctlLib.ProgressBar Termometro 
            Height          =   255
            Left            =   30
            TabIndex        =   4
            Top             =   4110
            Width           =   9915
            _ExtentX        =   17489
            _ExtentY        =   450
            _Version        =   393216
            Appearance      =   1
            Scrolling       =   1
         End
         Begin VB.Image Image2 
            Height          =   1005
            Left            =   7950
            Picture         =   "FrmCafCalculoCancelar.frx":091E
            Stretch         =   -1  'True
            Top             =   2850
            Width           =   1005
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            Caption         =   "Cancelamento do Calculo da Correção / Depreciação e Correção da Depreciação ..."
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   210
            Left            =   1590
            TabIndex        =   8
            Top             =   2430
            Width           =   6705
         End
         Begin VB.Label Label10 
            Alignment       =   2  'Center
            BackColor       =   &H8000000D&
            Caption         =   "EMPRESA"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   178
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H80000005&
            Height          =   225
            Left            =   3570
            TabIndex        =   7
            Top             =   2850
            Width           =   3000
         End
         Begin VB.Label LblMens 
            Alignment       =   2  'Center
            Caption         =   "LblMens"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   13.5
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H000000C0&
            Height          =   1665
            Left            =   180
            TabIndex        =   5
            Top             =   330
            Width           =   9555
         End
      End
   End
End
Attribute VB_Name = "FrmCafCalculoCancelar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim UltimoMes As String
Dim EmpresaBasica As String
Private Sub Form_Load()
    '****************************************************************************************************************************
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 850
    '****************************************************************************************************************************
    CarregaEmpresa
    '****************************************************************************************************************************
    EmpresaBasica = TblWorkEmp("Empresa")
    '****************************************************************************************************************************
    Dim FormsAberto As Form
    Dim Formulario As String
    For Tentativa = 1 To Forms.Count
    On Error Resume Next
    For A = 0 To Forms.Count
        Set FormsAberto = Forms(A)
        Formulario = UCase(Forms(A).Name)
            If Not (Left(Formulario, 3) = "MDI" Or Formulario = UCase(Me.Name)) Then
                Unload FormsAberto
            End If
        Next A
        On Error GoTo 0
    Next Tentativa
    DatasCalculo
End Sub
Private Sub DatasCalculo()
    '****************************************************************************************************************************
    MesAnterior = MDataAnt(Format(CDate(TblWorkEmp("Data")), "MMYY"))
    '****************************************************************************************************************************
    LblMens = " EMPRESA : " + EmpresaBasica + "      CANCELAMENTO DE TODOS OS CALCULOS" + Chr(13) + Chr(13) + Chr(13) + "VOLTANDO EM " + MDataUlt(MesAnterior)
    Termometro.Visible = False
     '****************************************************************************************************************************
    DoEvents
End Sub
'*********************************************************************************************************************************
'************************************************** EMPRESA **********************************************************************
'*********************************************************************************************************************************
Private Sub CarregaEmpresa()
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    ListaEmpresa.Clear
    '****************************************************************************************************************************
    SQL = " SELECT Codigo,Fantasia " + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + " CadEmpresa " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Codigo IN (SELECT Empresa FROM CafBens " + Chr(13)
    SQL = SQL + "            )" + Chr(13)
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
    For A = 0 To ListaEmpresa.ListCount - 1
        If Left(ListaEmpresa.List(A), 2) = TblWorkEmp("Empresa") Then
           ListaEmpresa.ListIndex = A
           Exit For
        End If
    Next A
    '****************************************************************************************************************************
    Screen.MousePointer = 0
End Sub
Private Sub ListaEmpresa_Click()
    EmpresaBasica = Left(ListaEmpresa.List(ListaEmpresa.ListIndex), 2)
    DatasCalculo
End Sub
Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub CmdOk_Click()
    '****************************************************************************************************************************
    MesAnterior = Format(CDate("01/" + Format(CDate(TblWorkEmp("Data")), "MM/YYYY")) - 1, "MM/YYYY")
    MesAtual = Format(CDate(TblWorkEmp("Data")), "MM/YYYY")
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    Titulo = Me.Caption
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = " DELETE CafBensCalc " + Chr(13)
    SQL = SQL + " WHERE Empresa  =  " + MSqlStr(EmpresaBasica) + Chr(13)
    SQL = SQL + " AND   SUBSTR(MesAno,4,4)||SUBSTR(MesAno,1,2) >= " + AspTip + Right(MesAtual, 4) + Left(MesAtual, 2) + AspTip
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = "SELECT COUNT(*) FROM CafBens " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa  =  " + MSqlStr(EmpresaBasica)
     Set TblCons = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    Termometro.Visible = True
    Termometro.Min = 0
    Termometro.Max = TblCons(0) + 1
    Termometro.Value = 0
    '****************************************************************************************************************************
    SQL = "SELECT * FROM CafBens " + Chr(13)
    SQL = SQL + " WHERE " + Chr(13)
    SQL = SQL + " Empresa  =  " + MSqlStr(EmpresaBasica)
    SQL = SQL + " ORDER BY Registro " + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        TblCons.MoveFirst
        While Not (TblCons.EOF)
            '********************************************************************************************************************
            Termometro.Value = Termometro.Value + 1
            '********************************************************************************************************************
            Me.Caption = Titulo + "    REGISTRO : " + TblCons("Registro")
            DoEvents
            '********************************************************************************************************************
            Registro = TblCons("Registro")
            '********************************************************************************************************************
            SQL = "SELECT * FROM CafBensCalc " + Chr(13)
            SQL = SQL + " WHERE Empresa  =  " + MSqlStr(EmpresaBasica)
            SQL = SQL + " AND   MesAno  =  " + MSqlStr(MesAnterior) + Chr(13)
            SQL = SQL + " AND   Registro =  " + MSqlStr(Registro)
            Set TblConsCalc = AbreTabela.SqlSELECT(SQL)
            If Not (TblConsCalc.EOF) Then
                SQL = "UPDATE CafBens SET " + Chr(13)
                SQL = SQL + " VrCorrecao = " + AspTip + MStr(TblConsCalc("VrAtualCorr")) + AspTip + ", " + Chr(13)          'VrCorrecao
                SQL = SQL + " VrCorrecaoDepr = " + AspTip + MStr(TblConsCalc("VrAtualCDepr")) + AspTip + ", " + Chr(13)     'VrMesCDepr
                SQL = SQL + " VrAtual = " + AspTip + MStr(TblConsCalc("VrAtualBase")) + AspTip + ", " + Chr(13)             'VrAtual
                SQL = SQL + " VrDepreciacao = " + AspTip + MStr(TblConsCalc("VrAtualDepr")) + AspTip + ", " + Chr(13)       'VrDepreciacao
                SQL = SQL + " UfirDepreciacao = " + AspTip + MStr(TblConsCalc("UfirAtualDepr")) + AspTip + ", " + Chr(13)   'UfirMesDepr
                SQL = SQL + " UfirAtual = " + AspTip + MStr(TblConsCalc("UfirAtualBase")) + AspTip + ", " + Chr(13)         'UfirAtual
                SQL = SQL + " DataCalculo = " + MSqlDat(MDataUlt(Format("01/" + MesAnterior, "MMYY"))) + Chr(13)            'DataCalculo
                SQL = SQL + " WHERE " + Chr(13)
                SQL = SQL + " Empresa  =  " + MSqlStr(EmpresaBasica) + Chr(13)
                SQL = SQL + " AND "
                SQL = SQL + " Registro =  " + MSqlStr(Registro)
                AbreTabela.SqlSELECT (SQL)
            Else
                SQL = "UPDATE CafBens SET " + Chr(13)
                SQL = SQL + " VrCorrecao = " + AspTip + MStr(0) + AspTip + ", " + Chr(13)                                    'VrCorrecao
                SQL = SQL + " VrDepreciacao = " + AspTip + MStr(0) + AspTip + ", " + Chr(13)                                 'VrDepreciacao
                SQL = SQL + " VrCorrecaoDepr = " + AspTip + MStr(0) + AspTip + ", " + Chr(13)                                'VrMesCDepr
                SQL = SQL + " VrAtual = " + AspTip + MStr(0) + AspTip + ", " + Chr(13)                                       'VrAtual
                SQL = SQL + " UfirDepreciacao = " + AspTip + MStr(0) + AspTip + ", " + Chr(13)                               'UfirMesDepr
                SQL = SQL + " UfirAtual = " + AspTip + MStr(0) + AspTip + ", " + Chr(13)                                     'UfirAtual
                SQL = SQL + " DataCalculo = Aquisicao" + " " + Chr(13)                                                       'DataCalculo
                SQL = SQL + " WHERE " + Chr(13)
                SQL = SQL + " Empresa  =  " + MSqlStr(EmpresaBasica) + Chr(13)
                SQL = SQL + " AND "
                SQL = SQL + " Registro =  " + MSqlStr(Registro)
                AbreTabela.SqlSELECT (SQL)
            End If
            TblCons.MoveNext
        Wend
    End If
    Termometro.Value = Termometro.Max
    Me.Caption = Titulo
    Set TblCons = Nothing
    Arquivo.CommitTrans
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
End Sub
