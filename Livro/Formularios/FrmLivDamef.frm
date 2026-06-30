VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmLivDamef 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Damef-Declaração Anual do Movimento Econômico e Fiscal"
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
   Icon            =   "FrmLivDamef.frx":0000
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
      Begin VB.Frame FraData 
         Height          =   960
         Left            =   100
         TabIndex        =   5
         Top             =   4000
         Width           =   4400
         Begin VB.TextBox TxtDataMax 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   3000
            MaxLength       =   10
            TabIndex        =   7
            Top             =   400
            Width           =   1100
         End
         Begin VB.TextBox TxtDataMin 
            Alignment       =   2  'Center
            Height          =   315
            Left            =   1000
            MaxLength       =   10
            TabIndex        =   6
            Top             =   400
            Width           =   1100
         End
         Begin VB.Label Label6 
            AutoSize        =   -1  'True
            Caption         =   "A"
            Height          =   195
            Left            =   2500
            TabIndex        =   9
            Top             =   400
            Width           =   105
         End
         Begin VB.Label Label5 
            AutoSize        =   -1  'True
            Caption         =   "Data:"
            Height          =   195
            Left            =   100
            TabIndex        =   8
            Top             =   400
            Width           =   390
         End
      End
      Begin VB.CommandButton CmdImpOK 
         Height          =   450
         Left            =   100
         Picture         =   "FrmLivDamef.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   5870
         Width           =   1800
      End
      Begin VB.CommandButton CmdImpCancel 
         Height          =   450
         Left            =   2700
         Picture         =   "FrmLivDamef.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   4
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
         Height          =   3570
         Left            =   105
         TabIndex        =   1
         ToolTipText     =   "Duplo click para trocar nomes"
         Top             =   150
         Width           =   4395
         _Version        =   65536
         _ExtentX        =   7752
         _ExtentY        =   6297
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
            Height          =   3030
            Left            =   150
            Sorted          =   -1  'True
            TabIndex        =   2
            Top             =   360
            Width           =   4035
         End
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   255
         Left            =   100
         Top             =   5200
         Visible         =   0   'False
         Width           =   4400
         _ExtentX        =   7752
         _ExtentY        =   450
         BackColor       =   12632256
         ForeColor       =   16777215
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         FillColor       =   255
         Picture         =   "FrmLivDamef.frx":091E
         FillStyle       =   1
         Value           =   50
         FillAppearance  =   1
         CaptionStyle    =   1
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "DAMEF"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   330
         Left            =   8370
         TabIndex        =   10
         Top             =   3870
         Width           =   1035
      End
      Begin VB.Image Image1 
         Height          =   3315
         Left            =   6150
         Picture         =   "FrmLivDamef.frx":093A
         Top             =   1080
         Width           =   3420
      End
   End
End
Attribute VB_Name = "FrmLivDamef"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim Titulo As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    TxtDataMin = "01/01/" + Format(TblWorkEmp("Data"), "YYYY")
    TxtDataMax = "31/12/" + Format(TblWorkEmp("Data"), "YYYY")
    '****************************************************************************************************************************
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    Relatorios
    '****************************************************************************************************************************
    Titulo = Me.Caption
    On Error Resume Next
    ListaRelatorio.ListIndex = 0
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
Private Sub TxtDataMin_GotFocus()
    If TxtDataMin = "" Or Val(TxtDataMin) = 0 Then
        TxtDataMin = CStr(TblWorkEmp("DataMin"))
    End If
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataMin_LostFocus()
    TxtDataMin.BackColor = &H80000005
    If Len(TxtDataMin) <> 0 Then
        Set Foco = Me.TxtDataMin
        MascTip = "##/##/####": MascCpo = TxtDataMin: Mascara: TxtDataMin = MascRet
    End If
End Sub
'*********************************************************************************************************************************
Private Sub TxtDataMax_GotFocus()
    If TxtDataMax = "" Or Val(TxtDataMax) = 0 Then
        TxtDataMax = CStr(TblWorkEmp("DataMax"))
    End If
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
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = Asc(".") Then KeyAscii = Asc(","): Exit Sub
    If KeyAscii = Asc("/") Or KeyAscii = Asc("/") Then Exit Sub
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: Sendkeys "{TAB}": Exit Sub
    If KeyAscii < Asc("0") Or KeyAscii > Asc("9") Then KeyAscii = 0: Exit Sub
End Sub
Private Sub TxtDataMax_LostFocus()
    TxtDataMax.BackColor = &H80000005
    If Len(TxtDataMax) <> 0 Then
        Set Foco = Me.TxtDataMax
        MascTip = "##/##/####": MascCpo = TxtDataMax: Mascara: TxtDataMax = MascRet
    End If
End Sub
Private Sub CmdImpOK_Click()
    '****************************************************************************************************************************
    If ListaRelatorio.ListIndex < 0 Then
        MsgBox "Selecione um Relatório ...", vbExclamation, "Atenção !!!"
        ListaRelatorio.SetFocus
        Exit Sub
    End If
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Termometro.Value = 0
    Termometro.Min = 0
    Termometro.Max = 100
    Termometro.Visible = True
    '****************************************************************************************************************************
    Titulo = Me.Caption
    '****************************************************************************************************************************
    DamefRes
    DamefGI
    DamefVaf
    DamefVafEx
    '****************************************************************************************************************************
    Termometro.Value = Termometro.Max
    '****************************************************************************************************************************
    Termometro.Visible = False
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio..."
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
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
Private Sub DamefRes()
    Me.Caption = "Criando Tabela Auxiliar..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivDamefResRel"
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa                 VARCHAR2(2)  ," + Chr(13)
    SQL = SQL + " DataInicial             DATE  ," + Chr(13)
    SQL = SQL + " DataFinal               DATE  ," + Chr(13)
    SQL = SQL + " EntSai                  VARCHAR2(10)  ," + Chr(13)
    SQL = SQL + " Origem                  VARCHAR2(25)  ," + Chr(13)
    SQL = SQL + " Especie                 VARCHAR2(20)  ," + Chr(13)
    SQL = SQL + " ValorContabil           NUMBER(16,4) DEFAULT " + MSqlNum("0") + "," + Chr(13)
    SQL = SQL + " BaseCalculoIcms         NUMBER(16,4) DEFAULT " + MSqlNum("0") + "," + Chr(13)
    SQL = SQL + " ImpostoIcms             NUMBER(16,4) DEFAULT " + MSqlNum("0") + "," + Chr(13)
    SQL = SQL + " NaoTributadoIcms        NUMBER(16,4) DEFAULT " + MSqlNum("0") + ")" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '******************************************************************************************************************
    SQL = " CREATE INDEX IX_LivDamefResRel ON " + "T" + UsuarioCodigo + "_LivDamefResRel (Empresa,EntSai,Origem,Especie) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Compras 1-NO ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-ENTRADAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-NO ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("01-COMPRAS") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsNe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('1101','1102','1126','1401','1403','1501','1651','1653')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Compras 2-FORA DO ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-ENTRADAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-FORA DO ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("01-COMPRAS") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsFe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('2101','2102','2103','2104','2105','2106','2107','2108','2109','2110','2111','2112','2113','2114','2115','2116''2117','2118','2119','2120','2121','2122','2123','2124','2125','2126','2401','2403','2501','2651','2653')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Compras 3-DO EXTERIOR..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-ENTRADAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("3-DO EXTERIOR") + " ," + Chr(13)
    SQL = SQL + MSqlStr("01-COMPRAS") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsEx," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('3101','3102','3103','3104','3105','3106','3107','3108','3109','3110','3111','3112','3113','3114','3115','3116''3117','3118','3119','3120','3121','3122','3123','3124','3125','3126','3127','3651','3652','3653')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Transferências 1-NO ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-ENTRADAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-NO ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("02-TRANSFERÊNCIAS") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsNe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('1151','1152','1154','1408','1409','1451','1452','1658','1659')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Transferências 2-FORA DO ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-ENTRADAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-FORA DO ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("02-TRANSFERÊNCIAS") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsFe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('2151','2152','2153','2154','2408','2409','2658','2659')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Transferências 3-DO EXTERIOR..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-ENTRADAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("3-DO EXTERIOR") + " ," + Chr(13)
    SQL = SQL + MSqlStr("02-TRANSFERÊNCIAS") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsEx," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('3151','3152','3153','3154','3408','3409','3658','3659')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Devoluções 1-NO ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-ENTRADAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-NO ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("03-DEVOLUÇÕES") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsNe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('1201','1202','1209','1410','1411','1503','1504','1660','1662')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Devoluções 2-FORA DO ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-ENTRADAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-FORA DO ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("03-DEVOLUÇÕES") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsFe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('2201','2202','2203','2204','2205','2206','2207','2208','2209','2410','2411','2503','2504','2660','2661','2662')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Devoluções 3-DO EXTERIOR..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-ENTRADAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("3-DO EXTERIOR") + " ," + Chr(13)
    SQL = SQL + MSqlStr("03-DEVOLUÇÕES") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsEx," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('3201','3202','3203','3204','3205','3206','3207','3208','3209','3410','3411','3503')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Energia Elétrica 1-NO ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-ENTRADAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-NO ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("04-ENERGIA ELÉTRICA") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsNe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('1251','1252','1253','1254','1255','1256','1257')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Energia Elétrica 2-FORA DO ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-ENTRADAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-FORA DO ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("04-ENERGIA ELÉTRICA") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsFe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('2251','2252','2253','2254','2255','2256','2257')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Energia Elétrica 3-DO EXTERIOR..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-ENTRADAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("3-DO EXTERIOR") + " ," + Chr(13)
    SQL = SQL + MSqlStr("04-ENERGIA ELÉTRICA") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsEx," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('3251')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Comunicações 1-NO ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-ENTRADAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-NO ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("05-COMUNICAÇÕES") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsNe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('1301','1302','1303','1304','1305','1306')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Comunicações 2-FORA DO ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-ENTRADAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-FORA DO ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("05-COMUNICAÇÕES") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsFe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('2301','2302','2303','2304','2305','2306')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Comunicações 3-DO EXTERIOR..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-ENTRADAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("3-DO EXTERIOR") + " ," + Chr(13)
    SQL = SQL + MSqlStr("05-COMUNICAÇÕES") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsEx," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('3301')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Transportes 1-NO ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-ENTRADAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-NO ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("06-TRANSPORTES") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsNe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('1351','1352','1353','1354','1355','1356','1357','1358','1359','1360','1931','1932')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Transportes 2-FORA DO ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-ENTRADAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-FORA DO ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("06-TRANSPORTES") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsFe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('2351','2352','2353','2354','2355','2356','2931','2932')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Transportes 3-DO EXTERIOR..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-ENTRADAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("3-DO EXTERIOR") + " ," + Chr(13)
    SQL = SQL + MSqlStr("06-TRANSPORTES") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsEx," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('3351','3352','3353','3354','3355','3356')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Outras 1-NO ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-ENTRADAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-NO ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("07-OUTRAS") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsNe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('1128','1406','1407','1414','1415','1505','1506','1551','1552','1553','1554','1555','1556','1557','1601','1602','1603','1604','1605','1663','1664','1901','1902','1903','1904','1905','1906','1907','1908','1909','1910','1911','1912','1913','1914','1915','1916','1917','1918','1919','1920','1921','1922','1923','1924','1925','1926','1933','1934','1935','1936','1937','1938','1939','1940','1941','1942','1943','1944','1945','1946','1947','1948','1949','1933','1934','1935','1936','1937','1938','1939','1940','1941','1942','1943','1944','1945','1946','1947','1948','1949')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Outras 2-FORA DO ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-ENTRADAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-FORA DO ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("07-OUTRAS") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsFe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('2128','2406','2407','2414','2415','2505','2506','2551','2552','2553','2554','2555','2556','2557','2603','2663','2664','2901','2902','2903','2904','2905','2906','2907','2908','2909','2910','2911','2912','2913','2914','2915','2916','2917','2918','2919','2920','2921','2922','2923','2924','2925','2926','2933','2934','2935','2936','2937','2938','2939','2940','2941','2942','2943','2944','2945','2946','2947','2948','2949')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Outras 3-DO EXTERIOR..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-ENTRADAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("3-DO EXTERIOR") + " ," + Chr(13)
    SQL = SQL + MSqlStr("07-OUTRAS") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsEx," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    Cfop IN('3128','3551','3552','3553','3554','3555','3556','3930','3949')" + Chr(13)
    SQL = SQL + " AND    DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Vendas 1-PARA O ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-SAÍDAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-PARA O ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("01-VENDAS") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsNe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('5101','5102','5103','5104','5105','5106','5107','5108','5109','5110','5111','5112','5113','5114','5115','5116','5117','5118','5119','5120','5121','5122','5123','5124','5125','5401','5402','5403','5404','5405','5501','5502','5651','5652','5653','5654','5655','5656','5667')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Vendas 2-PARA FORA DO ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-SAÍDAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-PARA FORA DO ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("01-VENDAS") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsFe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('6101','6102','6103','6104','6105','6106','6107','6108','6109','6110','6111','6112','6113','6114','6115','6116','6117','6118','6119','6120','6121','6122','6123','6124','6125','6401','6402','6403','6404','6501','6502','6651','6652','6653','6654','6655','6656','6667')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Vendas 3-PARA O EXTERIOR..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-SAÍDAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("3-PARA O EXTERIOR") + " ," + Chr(13)
    SQL = SQL + MSqlStr("01-VENDAS") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsEx," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('7101','7102','7103','7104','7105','7106','7107','7108','7109','7110','7111','7112','7113','7114','7115','7116','7117','7118','7119','7120','7121','7122','7123','7124','7125','7126','7127','7501','7651','7654','7667')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Transferências 1-PARA O ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-SAÍDAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-PARA O ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("02-TRANSFERÊNCIAS") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsNe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('5151','5152','5153','5154','5155','5156','5408','5409','5451','5658','5659')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Transferências 2-PARA FORA DO ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-SAÍDAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-PARA FORA DO ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("02-TRANSFERÊNCIAS") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsFe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('6151','6152','6153','6154','6155','6156','6408','6409','6658','6659')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Transferências 3-PARA O EXTERIOR..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-SAÍDAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("3-PARA O EXTERIOR") + " ," + Chr(13)
    SQL = SQL + MSqlStr("02-TRANSFERÊNCIAS") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsEx," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('7151','7152','7153','7154','7155','7156','7408','7409','7658','7659')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Devoluções 1-PARA O ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-SAÍDAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-PARA O ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("03-DEVOLUÇÕES") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsNe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('5201','5202','5203','5204','5205','5206','5207','5208','5209','5410','5411','5503','5660','5661','5662')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Devoluções 2-PARA FORA DO ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-SAÍDAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-PARA FORA DO ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("03-DEVOLUÇÕES") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsFe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('6201','6202','6203','6204','6205','6206','6207','6208','6209','6410','6411','6503','6660','6661','6662')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Devoluções 3-PARA O EXTERIOR..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-SAÍDAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("3-PARA O EXTERIOR") + " ," + Chr(13)
    SQL = SQL + MSqlStr("03-DEVOLUÇÕES") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsEx," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('7201','7202','7203','7204','7205','7206','7207','7211')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Energia Elétrica 1-PARA O ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-SAÍDAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-PARA O ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("04-ENERGIA ELÉTRICA") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsNe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('5251','5252','5253','5254','5255','5256','5257','5258')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Energia Elétrica 2-PARA FORA DO ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-SAÍDAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-PARA FORA DO ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("04-ENERGIA ELÉTRICA") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsFe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('6251','6252','6253','6254','6255','6256','6257','6258')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Energia Elétrica 3-PARA O EXTERIOR..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-SAÍDAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("3-PARA O EXTERIOR") + " ," + Chr(13)
    SQL = SQL + MSqlStr("04-ENERGIA ELÉTRICA") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsEx," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('7251')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Comunicações 1-PARA O ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-SAÍDAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-PARA O ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("05-COMUNICAÇÕES") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsNe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('5301','5302','5303','5304','5305','5306','5307')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Comunicações 2-PARA FORA DO ESTADO..."
    '****************************************************************************************************************************
     SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-SAÍDAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-PARA FORA DO ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("05-COMUNICAÇÕES") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsFe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('6301','6302','6303','6304','6305','6306','6307')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Comunicações 3-PARA O EXTERIOR..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-SAÍDAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("3-PARA O EXTERIOR") + " ," + Chr(13)
    SQL = SQL + MSqlStr("05-COMUNICAÇÕES") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsEx," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('7301')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Transportes 1-PARA O ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-SAÍDAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-PARA O ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("06-TRANSPORTES") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsNe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('5351','5352','5353','5354','5355','5356','5357','5358','5359','5360','5931','5932')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Transportes 2-PARA FORA DO ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-SAÍDAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-PARA FORA DO ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("06-TRANSPORTES") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsFe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('6351','6352','6353','6354','6355','6356','6357','6358','6359','6360','6931','6932')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Transportes 3-PARA O EXTERIOR..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-SAÍDAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("3-PARA O EXTERIOR") + " ," + Chr(13)
    SQL = SQL + MSqlStr("06-TRANSPORTES") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsEx," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('7358')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Outras 1-PARA O ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-SAÍDAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-PARA O ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("07-OUTRAS") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsNe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN ('5210','5412','5413','5414','5415','5504','5505','5551','5552','5553','5554','5555','5556','5557','5601','5602','5603','5604','5605','5606','5657','5663','5664','5665','5666','5901','5902','5903','5904','5905','5906','5907','5908','5909','5910','5911','5912','5913','5914','5915','5916','5917','5918','5919','5920','5921','5922','5923','5924','5925','5926','5927','5928','5929','5933','5934','5935','5936','5937','5938','5939','5940','5941','5942','5943','5944','5945','5946','5947','5948','5949')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Outras 2-PARA FORA DO ESTADO..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-SAÍDAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-PARA FORA DO ESTADO") + " ," + Chr(13)
    SQL = SQL + MSqlStr("07-OUTRAS") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsFe," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('6210','6412','6413','6414','6415','6504','6551','6552','6553','6554','6555','6556','6557','6603','6657','6663','6664','6665','6666','6901','6902','6903','6904','6905','6906','6907','6908','6909','6910','6911','6912','6913','6914','6915','6916','6917','6918','6919','6920','6921','6922','6923','6924','6925','6926','6927','6928','6929','6933','6934','6935','6936','6937','6938','6939','6940','6941','6942','6943','6944','6945','6946','6947','6948','6949')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Outras 3-PARA O EXTERIOR..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefResRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-SAÍDAS") + " ," + Chr(13)
    SQL = SQL + MSqlStr("3-PARA O EXTERIOR") + " ," + Chr(13)
    SQL = SQL + MSqlStr("07-OUTRAS") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS ValorContabil," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(BaseCalculoIcms,0)),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ImpostoIcms,0)),0) AS ImpostoIcmsEx," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(IsentasIcms,0) +NVL(OutrasIcms,0) + NVL(ImpostoIpi,0) + NVL(IcmsSt,0)),0) AS NaoTributadoIcms" + Chr(13)
    SQL = SQL + " FROM   LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE  Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND    DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND    Cfop IN('7210','7551','7553','7554','7555','7556','7930','7949')" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
End Sub
Private Sub DamefGI()
    '****************************************************************************************************************************
    Me.Caption = "Criando Tabela Auxiliar por UF..."
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivDamefGIRel"
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivDamefGIRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa                 VARCHAR2(2)  ," + Chr(13)
    SQL = SQL + " DataInicial             DATE  ," + Chr(13)
    SQL = SQL + " DataFinal               DATE  ," + Chr(13)
    SQL = SQL + " EntSai                  VARCHAR2(10)  ," + Chr(13)
    SQL = SQL + " UF                      VARCHAR2(2)   ," + Chr(13)
    SQL = SQL + " ValorContabil           NUMBER(16,4) DEFAULT " + MSqlNum("0") + "," + Chr(13)
    SQL = SQL + " ValorContabilNC         NUMBER(16,4) DEFAULT " + MSqlNum("0") + "," + Chr(13)
    SQL = SQL + " BaseCalculoIcms         NUMBER(16,4) DEFAULT " + MSqlNum("0") + "," + Chr(13)
    SQL = SQL + " BaseCalculoIcmsNC       NUMBER(16,4) DEFAULT " + MSqlNum("0") + "," + Chr(13)
    SQL = SQL + " Outras                  NUMBER(16,4) DEFAULT " + MSqlNum("0") + "," + Chr(13)
    SQL = SQL + " StPetroleoEnergia       NUMBER(16,4) DEFAULT " + MSqlNum("0") + "," + Chr(13)
    SQL = SQL + " StOutras                NUMBER(16,4) DEFAULT " + MSqlNum("0") + ")" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '******************************************************************************************************************
    SQL = " CREATE INDEX LivDamefGIRel ON " + "T" + UsuarioCodigo + "_LivDamefResRel (Empresa,EntSai,UF) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Compras por Estado..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefGIRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-ENTRADAS") + " ," + Chr(13)
    SQL = SQL + " UF," + Chr(13)
    SQL = SQL + " NVL(SUM(ValorContabil),0)ValorContabil," + Chr(13)
    SQL = SQL + " SUM(ValorContabilNc) AS ValorContabilNc," + Chr(13)
    SQL = SQL + " SUM(BaseCalculoIcms) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + " SUM(BaseCalculoIcmsNC) AS BaseCalculoIcmsNC," + Chr(13)
    SQL = SQL + " SUM(Outras) Outras," + Chr(13)
    SQL = SQL + " SUM(St_Petroleo_Energ) St_Petroleo_Energ," + Chr(13)
    SQL = SQL + " SUM(St_Outros) St_Outros" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + "     (" + Chr(13)
    SQL = SQL + "      SELECT UF," + Chr(13)
    SQL = SQL + "      NVL(ROUND(SUM(ValorContabil),2),0) AS ValorContabil," + Chr(13)
    SQL = SQL + "      0 AS ValorContabilNc," + Chr(13)
    SQL = SQL + "      NVL(ROUND(SUM(BaseCalculoIcms),2),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + "      0 AS BaseCalculoIcmsNc," + Chr(13)
    SQL = SQL + "      NVL(ROUND(SUM(OutraSicMs + ImpostoIpi),2),0) AS Outras," + Chr(13)
    SQL = SQL + "      0 AS St_Petroleo_Energ," + Chr(13)
    SQL = SQL + "      NVL(ROUND(SUM(IcmsSt),2),0) AS St_Outros" + Chr(13)
    SQL = SQL + "      FROM LivEntradaApu" + Chr(13)
    SQL = SQL + "      WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "      AND   DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + "      AND   Cfop IN ('2101','2102','2103','2104','2105','2106','2107','2108','2109','2110','2111','2112','2113','2114','2115','2116','2117','2118','2119','2120','2121','2122','2123','2124','2125','2126','2401','2403','2501','2651','2653'," + Chr(13)
    SQL = SQL + "                     '2151','2152','2153','2154','2408','2409','2658','2659','2201','2202','2203','2204','2205','2206','2207','2208','2209','2410','2411','2503'," + Chr(13)
    SQL = SQL + "                     '2504','2660','2661','2662'," + Chr(13)
    SQL = SQL + "                     '2301','2302','2303','2304','2305','2306'," + Chr(13)
    SQL = SQL + "                     '2351','2352','2353','2354','2355','2356','2931','2932'," + Chr(13)
    SQL = SQL + "                     '2128','2406','2407','2414','2415','2505','2506','2551','2552','2553','2554','2555','2556','2557','2603','2663','2664','2901','2902','2903','2904','2905','2906','2907','2908','2909','2910','2911','2912','2913','2914','2915','2916','2917','2918','2919','2920','2921','2922','2923','2924','2925','2926','2933','2934','2935','2936','2937','2938','2939','2940','2941','2942','2943','2944','2945','2946','2947','2948','2949'" + Chr(13)
    SQL = SQL + "                    )" + Chr(13)
    SQL = SQL + "      GROUP BY UF" + Chr(13)
    SQL = SQL + "      UNION " + Chr(13)
    SQL = SQL + "      SELECT UF," + Chr(13)
    SQL = SQL + "      NVL(ROUND(SUM(ValorContabil),2),0) AS ValorContabil," + Chr(13)
    SQL = SQL + "      0 AS ValorContabilNc," + Chr(13)
    SQL = SQL + "      NVL(ROUND(SUM(BaseCalculoIcms),2),0) AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + "      0 AS BaseCalculoIcmsNc," + Chr(13)
    SQL = SQL + "      NVL(ROUND(SUM(OutraSicMs + ImpostoIpi),2),0) AS Outras," + Chr(13)
    SQL = SQL + "      NVL(ROUND(SUM(IcmsSt),2),0) AS St_Petroleo_Energ," + Chr(13)
    SQL = SQL + "      0 AS St_Outros" + Chr(13)
    SQL = SQL + "      FROM LivEntradaApu" + Chr(13)
    SQL = SQL + "      WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "      AND   DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + "      AND   Cfop IN ('2251','2252','2253','2254','2255','2256','2257')" + Chr(13)
    SQL = SQL + "      GROUP BY UF" + Chr(13)
    SQL = SQL + "     ) " + Chr(13)
    SQL = SQL + " GROUP BY UF"
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Vendas por Estado..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefGIRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-SAÍDAS") + " ," + Chr(13)
    SQL = SQL + " UF," + Chr(13)
    SQL = SQL + " NVL(SUM(ValorContabil),0)ValorContabil," + Chr(13)
    SQL = SQL + " SUM(ValorContabilNc) AS ValorContabilNc," + Chr(13)
    SQL = SQL + " SUM(BaseCalculoIcms) BaseCalculoIcms," + Chr(13)
    SQL = SQL + " SUM(BaseCalculoIcmsNC) AS BaseCalculoIcmsNC," + Chr(13)
    SQL = SQL + " SUM(Outras) Outras," + Chr(13)
    SQL = SQL + " SUM(St_Petroleo_Energ) St_Petroleo_Energ," + Chr(13)
    SQL = SQL + " SUM(St_Outros) St_Outros" + Chr(13)
    SQL = SQL + " FROM " + Chr(13)
    SQL = SQL + "     (" + Chr(13)
    SQL = SQL + "      SELECT UF," + Chr(13)
    SQL = SQL + "      NVL(ROUND(SUM(ValorContabil),2),0) ValorContabil," + Chr(13)
    SQL = SQL + "      0 AS ValorContabilNc," + Chr(13)
    SQL = SQL + "      NVL(ROUND(SUM(BaseCalculoIcms),2),0) BaseCalculoIcms," + Chr(13)
    SQL = SQL + "      0 AS BaseCalculoIcmsNc," + Chr(13)
    SQL = SQL + "      NVL(ROUND(SUM(OutraSicMs + ImpostoIpi),2),0) Outras," + Chr(13)
    SQL = SQL + "      0 St_Petroleo_Energ," + Chr(13)
    SQL = SQL + "      NVL(ROUND(SUM(IcmsSt),2),0) St_Outros" + Chr(13)
    SQL = SQL + "      FROM LivSaidaApu" + Chr(13)
    SQL = SQL + "      WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "      AND   DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + "      AND   SUBSTR(Cfop,1,1)='6'" + Chr(13)
    SQL = SQL + "      AND   Cfop NOT IN ('6107','6108','6258','6307','6357')" + Chr(13)
    SQL = SQL + "      GROUP BY UF" + Chr(13)
    SQL = SQL + "      UNION " + Chr(13)
    SQL = SQL + "      SELECT UF," + Chr(13)
    SQL = SQL + "      0 AS ValorContabil," + Chr(13)
    SQL = SQL + "      NVL(ROUND(SUM(ValorContabil),2),0) ValorContabilNc," + Chr(13)
    SQL = SQL + "      0 AS BaseCalculoIcms," + Chr(13)
    SQL = SQL + "      NVL(ROUND(SUM(BaseCalculoIcmsNc),2),0) BaseCalculoIcmsNc," + Chr(13)
    SQL = SQL + "      NVL(ROUND(SUM(OutraSicMs + ImpostoIpi),2),0) Outras," + Chr(13)
    SQL = SQL + "      NVL(ROUND(SUM(IcmsSt),2),0) St_Petroleo_Energ," + Chr(13)
    SQL = SQL + "      0 St_Outros" + Chr(13)
    SQL = SQL + "      FROM LivSaidaApu" + Chr(13)
    SQL = SQL + "      WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "      AND   DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + "      AND   Cfop IN ('6107','6108','6258','6307','6357')" + Chr(13)
    SQL = SQL + "      GROUP BY UF" + Chr(13)
    SQL = SQL + "     ) " + Chr(13)
    SQL = SQL + " GROUP BY UF"
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
End Sub
Private Sub DamefVaf()
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Criando Tabela Auxiliar VAF ENT/SAI..."
   '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivDamefVafRel"
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivDamefVafRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa                 VARCHAR2(2)  ," + Chr(13)
    SQL = SQL + " DataInicial             DATE  ," + Chr(13)
    SQL = SQL + " DataFinal               DATE  ," + Chr(13)
    SQL = SQL + " Descricao               VARCHAR2(50)  ," + Chr(13)
    SQL = SQL + " Entrada                 NUMBER(16,4) DEFAULT " + MSqlNum("0") + "," + Chr(13)
    SQL = SQL + " Saida                   NUMBER(16,4) DEFAULT " + MSqlNum("0") + ")" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '******************************************************************************************************************
    SQL = " CREATE INDEX LivDamefVafRel ON " + "T" + UsuarioCodigo + "_LivDamefResRel (Empresa,EntSai,Especie) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Compras VAF ..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-SUBSTITUIÇÃO TRIBUTÁRIA") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(IcmsSt),0)AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '1101','1102','1126','1401','1403','1501','1651','1653'," + Chr(13) ' --> 01 COMPRAS NE
    SQL = SQL + "                '2101','2102','2103','2104','2105','2106','2107','2108','2109','2110','2111','2112'," + Chr(13)
    SQL = SQL + "                '2113','2114','2115','2116','2117','2118','2119','2120','2121','2122','2123','2124'," + Chr(13)
    SQL = SQL + "                '2125','2126','2401','2403','2501','2651','2653'," + Chr(13) ' --> 01 COMPRAS FE
    SQL = SQL + "                '3101','3102','3103','3104','3105','3106','3107','3108','3109','3110','3111','3112'," + Chr(13)
    SQL = SQL + "                '3113','3114','3115','3116','3117','3118','3119','3120','3121','3122','3123','3124'," + Chr(13)
    SQL = SQL + "                '3125','3126','3127','3651','3652','3653'," + Chr(13) ' --> 01 COMPRAS EX
    SQL = SQL + "                '1151','1152','1154','1408','1409','1451','1452','1658','1659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS NE
    SQL = SQL + "                '2151','2152','2153','2154','2408','2409','2658','2659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS FE
    SQL = SQL + "                '1201','1202','1209','1410','1411','1503','1504','1660','1662'," + Chr(13) ' --> 03 DEVOLUÇÕES NE
    SQL = SQL + "                '2201','2202','2203','2204','2205','2206','2207','2208','2209'," + Chr(13)
    SQL = SQL + "                '2410','2411','2503','2504','2660','2661','2662'," + Chr(13) ' --> 03 DEVOLUÇÕES FE
    SQL = SQL + "                '3201','3202','3203','3204','3205','3206','3207','3208','3209','3410','3411','3503'," + Chr(13) ' --> 03 DEVOLUÇÕES EX
    SQL = SQL + "                '1251','1252','1253','1254','1255','1256','1257'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA NE
    SQL = SQL + "                '2251','2252','2253','2254','2255','2256','2257'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA FE
    SQL = SQL + "                '3251'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA FE
    SQL = SQL + "                '1301','1302','1303','1304','1305','1306'," + Chr(13) ' --> 05 COMUNICAÇÕES NE
    SQL = SQL + "                '2301','2302','2303','2304','2305','2306'," + Chr(13) ' --> 05 COMUNICAÇÕES FE
    SQL = SQL + "                '3301'," + Chr(13) ' --> 05 COMUNICAÇÕES EX
    SQL = SQL + "                '1351','1352','1353','1354','1355','1356','1357','1358','1359','1360','1931','1932'," + Chr(13) ' --> 06 TRANSPORTES NE
    SQL = SQL + "                '2351','2352','2353','2354','2355','2356','2931','2932'," + Chr(13) ' --> 06 TRANSPORTES FE
    SQL = SQL + "                '3351','3352','3353','3354','3355','3356'," + Chr(13) ' --> 06 TRANSPORTES EX
    SQL = SQL + "                '1128','1406','1407','1414','1415','1505','1506','1551','1552','1553','1554','1555'," + Chr(13)
    SQL = SQL + "                '1556','1557','1601','1602','1603','1604','1605','1663','1664','1901','1902','1903'," + Chr(13)
    SQL = SQL + "                '1904','1905','1906','1907','1908','1909','1910','1911','1912','1913','1914','1915'," + Chr(13)
    SQL = SQL + "                '1916','1917','1918','1919','1920','1921','1922','1923','1924','1925','1926','1933'," + Chr(13)
    SQL = SQL + "                '1934','1935','1936','1937','1938','1939','1940','1941','1942','1943','1944','1945'," + Chr(13)
    SQL = SQL + "                '1946','1947','1948','1949'," + Chr(13) ' --> 07 OUTRAS NE
    SQL = SQL + "                '2128','2406','2407','2414','2415','2505','2506','2551','2552','2553','2554','2555'," + Chr(13)
    SQL = SQL + "                '2556','2557','2603','2663','2664','2901','2902','2903','2904','2905','2906','2907'," + Chr(13)
    SQL = SQL + "                '2908','2909','2910','2911','2912','2913','2914','2915','2916','2917','2918','2919'," + Chr(13)
    SQL = SQL + "                '2920','2921','2922','2923','2924','2925','2926','2933','2934','2935','2936','2937'," + Chr(13)
    SQL = SQL + "                '2938','2939','2940','2941','2942','2943','2944','2945','2946','2947','2948','2949'," + Chr(13) ' --> 07 OUTRAS FE
    SQL = SQL + "                '3128','3551','3552','3553','3554','3555','3556','3930','3949'" + Chr(13) ' --> 07 OUTRAS EX
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-DIFERIMENTO") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '1101','1102','1126','1401','1403','1501','1651','1653'," + Chr(13) ' --> 01 COMPRAS NE
    SQL = SQL + "                '2101','2102','2103','2104','2105','2106','2107','2108','2109','2110','2111','2112'," + Chr(13)
    SQL = SQL + "                '2113','2114','2115','2116','2117','2118','2119','2120','2121','2122','2123','2124'," + Chr(13)
    SQL = SQL + "                '2125','2126','2401','2403','2501','2651','2653'," + Chr(13) ' --> 01 COMPRAS FE
    SQL = SQL + "                '3101','3102','3103','3104','3105','3106','3107','3108','3109','3110','3111','3112'," + Chr(13)
    SQL = SQL + "                '3113','3114','3115','3116','3117','3118','3119','3120','3121','3122','3123','3124'," + Chr(13)
    SQL = SQL + "                '3125','3126','3127','3651','3652','3653'," + Chr(13) ' --> 01 COMPRAS EX
    SQL = SQL + "                '1151','1152','1154','1408','1409','1451','1452','1658','1659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS NE
    SQL = SQL + "                '2151','2152','2153','2154','2408','2409','2658','2659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS FE
    SQL = SQL + "                '1201','1202','1209','1410','1411','1503','1504','1660','1662'," + Chr(13) ' --> 03 DEVOLUÇÕES NE
    SQL = SQL + "                '2201','2202','2203','2204','2205','2206','2207','2208','2209'," + Chr(13)
    SQL = SQL + "                '2410','2411','2503','2504','2660','2661','2662'," + Chr(13) ' --> 03 DEVOLUÇÕES FE
    SQL = SQL + "                '3201','3202','3203','3204','3205','3206','3207','3208','3209','3410','3411','3503'," + Chr(13) ' --> 03 DEVOLUÇÕES EX
    SQL = SQL + "                '1251','1252','1253','1254','1255','1256','1257'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA NE
    SQL = SQL + "                '2251','2252','2253','2254','2255','2256','2257'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA FE
    SQL = SQL + "                '3251'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA FE
    SQL = SQL + "                '1301','1302','1303','1304','1305','1306'," + Chr(13) ' --> 05 COMUNICAÇÕES NE
    SQL = SQL + "                '2301','2302','2303','2304','2305','2306'," + Chr(13) ' --> 05 COMUNICAÇÕES FE
    SQL = SQL + "                '3301'," + Chr(13) ' --> 05 COMUNICAÇÕES EX
    SQL = SQL + "                '1351','1352','1353','1354','1355','1356','1357','1358','1359','1360','1931','1932'," + Chr(13) ' --> 06 TRANSPORTES NE
    SQL = SQL + "                '2351','2352','2353','2354','2355','2356','2931','2932'," + Chr(13) ' --> 06 TRANSPORTES FE
    SQL = SQL + "                '3351','3352','3353','3354','3355','3356'," + Chr(13) ' --> 06 TRANSPORTES EX
    SQL = SQL + "                '1128','1406','1407','1414','1415','1505','1506','1551','1552','1553','1554','1555'," + Chr(13)
    SQL = SQL + "                '1556','1557','1601','1602','1603','1604','1605','1663','1664','1901','1902','1903'," + Chr(13)
    SQL = SQL + "                '1904','1905','1906','1907','1908','1909','1910','1911','1912','1913','1914','1915'," + Chr(13)
    SQL = SQL + "                '1916','1917','1918','1919','1920','1921','1922','1923','1924','1925','1926','1933'," + Chr(13)
    SQL = SQL + "                '1934','1935','1936','1937','1938','1939','1940','1941','1942','1943','1944','1945'," + Chr(13)
    SQL = SQL + "                '1946','1947','1948','1949'," + Chr(13) ' --> 07 OUTRAS NE
    SQL = SQL + "                '2128','2406','2407','2414','2415','2505','2506','2551','2552','2553','2554','2555'," + Chr(13)
    SQL = SQL + "                '2556','2557','2603','2663','2664','2901','2902','2903','2904','2905','2906','2907'," + Chr(13)
    SQL = SQL + "                '2908','2909','2910','2911','2912','2913','2914','2915','2916','2917','2918','2919'," + Chr(13)
    SQL = SQL + "                '2920','2921','2922','2923','2924','2925','2926','2933','2934','2935','2936','2937'," + Chr(13)
    SQL = SQL + "                '2938','2939','2940','2941','2942','2943','2944','2945','2946','2947','2948','2949'," + Chr(13) ' --> 07 OUTRAS FE
    SQL = SQL + "                '3128','3551','3552','3553','3554','3555','3556','3930','3949'" + Chr(13) ' --> 07 OUTRAS EX
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("3-SUSPENSÃO") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '1101','1102','1126','1401','1403','1501','1651','1653'," + Chr(13) ' --> 01 COMPRAS NE
    SQL = SQL + "                '2101','2102','2103','2104','2105','2106','2107','2108','2109','2110','2111','2112'," + Chr(13)
    SQL = SQL + "                '2113','2114','2115','2116','2117','2118','2119','2120','2121','2122','2123','2124'," + Chr(13)
    SQL = SQL + "                '2125','2126','2401','2403','2501','2651','2653'," + Chr(13) ' --> 01 COMPRAS FE
    SQL = SQL + "                '3101','3102','3103','3104','3105','3106','3107','3108','3109','3110','3111','3112'," + Chr(13)
    SQL = SQL + "                '3113','3114','3115','3116','3117','3118','3119','3120','3121','3122','3123','3124'," + Chr(13)
    SQL = SQL + "                '3125','3126','3127','3651','3652','3653'," + Chr(13) ' --> 01 COMPRAS EX
    SQL = SQL + "                '1151','1152','1154','1408','1409','1451','1452','1658','1659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS NE
    SQL = SQL + "                '2151','2152','2153','2154','2408','2409','2658','2659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS FE
    SQL = SQL + "                '1201','1202','1209','1410','1411','1503','1504','1660','1662'," + Chr(13) ' --> 03 DEVOLUÇÕES NE
    SQL = SQL + "                '2201','2202','2203','2204','2205','2206','2207','2208','2209'," + Chr(13)
    SQL = SQL + "                '2410','2411','2503','2504','2660','2661','2662'," + Chr(13) ' --> 03 DEVOLUÇÕES FE
    SQL = SQL + "                '3201','3202','3203','3204','3205','3206','3207','3208','3209','3410','3411','3503'," + Chr(13) ' --> 03 DEVOLUÇÕES EX
    SQL = SQL + "                '1251','1252','1253','1254','1255','1256','1257'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA NE
    SQL = SQL + "                '2251','2252','2253','2254','2255','2256','2257'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA FE
    SQL = SQL + "                '3251'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA FE
    SQL = SQL + "                '1301','1302','1303','1304','1305','1306'," + Chr(13) ' --> 05 COMUNICAÇÕES NE
    SQL = SQL + "                '2301','2302','2303','2304','2305','2306'," + Chr(13) ' --> 05 COMUNICAÇÕES FE
    SQL = SQL + "                '3301'," + Chr(13) ' --> 05 COMUNICAÇÕES EX
    SQL = SQL + "                '1351','1352','1353','1354','1355','1356','1357','1358','1359','1360','1931','1932'," + Chr(13) ' --> 06 TRANSPORTES NE
    SQL = SQL + "                '2351','2352','2353','2354','2355','2356','2931','2932'," + Chr(13) ' --> 06 TRANSPORTES FE
    SQL = SQL + "                '3351','3352','3353','3354','3355','3356'," + Chr(13) ' --> 06 TRANSPORTES EX
    SQL = SQL + "                '1128','1406','1407','1414','1415','1505','1506','1551','1552','1553','1554','1555'," + Chr(13)
    SQL = SQL + "                '1556','1557','1601','1602','1603','1604','1605','1663','1664','1901','1902','1903'," + Chr(13)
    SQL = SQL + "                '1904','1905','1906','1907','1908','1909','1910','1911','1912','1913','1914','1915'," + Chr(13)
    SQL = SQL + "                '1916','1917','1918','1919','1920','1921','1922','1923','1924','1925','1926','1933'," + Chr(13)
    SQL = SQL + "                '1934','1935','1936','1937','1938','1939','1940','1941','1942','1943','1944','1945'," + Chr(13)
    SQL = SQL + "                '1946','1947','1948','1949'," + Chr(13) ' --> 07 OUTRAS NE
    SQL = SQL + "                '2128','2406','2407','2414','2415','2505','2506','2551','2552','2553','2554','2555'," + Chr(13)
    SQL = SQL + "                '2556','2557','2603','2663','2664','2901','2902','2903','2904','2905','2906','2907'," + Chr(13)
    SQL = SQL + "                '2908','2909','2910','2911','2912','2913','2914','2915','2916','2917','2918','2919'," + Chr(13)
    SQL = SQL + "                '2920','2921','2922','2923','2924','2925','2926','2933','2934','2935','2936','2937'," + Chr(13)
    SQL = SQL + "                '2938','2939','2940','2941','2942','2943','2944','2945','2946','2947','2948','2949'," + Chr(13) ' --> 07 OUTRAS FE
    SQL = SQL + "                '3128','3551','3552','3553','3554','3555','3556','3930','3949'" + Chr(13) ' --> 07 OUTRAS EX
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("4-ISENÇÃO") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM((IsentasIcms) ),0)AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '1101','1102','1126','1401','1403','1501','1651','1653'," + Chr(13) ' --> 01 COMPRAS NE
    SQL = SQL + "                '2101','2102','2103','2104','2105','2106','2107','2108','2109','2110','2111','2112'," + Chr(13)
    SQL = SQL + "                '2113','2114','2115','2116','2117','2118','2119','2120','2121','2122','2123','2124'," + Chr(13)
    SQL = SQL + "                '2125','2126','2401','2403','2501','2651','2653'," + Chr(13) ' --> 01 COMPRAS FE
    SQL = SQL + "                '3101','3102','3103','3104','3105','3106','3107','3108','3109','3110','3111','3112'," + Chr(13)
    SQL = SQL + "                '3113','3114','3115','3116','3117','3118','3119','3120','3121','3122','3123','3124'," + Chr(13)
    SQL = SQL + "                '3125','3126','3127','3651','3652','3653'," + Chr(13) ' --> 01 COMPRAS EX
    SQL = SQL + "                '1151','1152','1154','1408','1409','1451','1452','1658','1659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS NE
    SQL = SQL + "                '2151','2152','2153','2154','2408','2409','2658','2659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS FE
    SQL = SQL + "                '1201','1202','1209','1410','1411','1503','1504','1660','1662'," + Chr(13) ' --> 03 DEVOLUÇÕES NE
    SQL = SQL + "                '2201','2202','2203','2204','2205','2206','2207','2208','2209'," + Chr(13)
    SQL = SQL + "                '2410','2411','2503','2504','2660','2661','2662'," + Chr(13) ' --> 03 DEVOLUÇÕES FE
    SQL = SQL + "                '3201','3202','3203','3204','3205','3206','3207','3208','3209','3410','3411','3503'," + Chr(13) ' --> 03 DEVOLUÇÕES EX
    SQL = SQL + "                '1251','1252','1253','1254','1255','1256','1257'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA NE
    SQL = SQL + "                '2251','2252','2253','2254','2255','2256','2257'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA FE
    SQL = SQL + "                '3251'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA FE
    SQL = SQL + "                '1301','1302','1303','1304','1305','1306'," + Chr(13) ' --> 05 COMUNICAÇÕES NE
    SQL = SQL + "                '2301','2302','2303','2304','2305','2306'," + Chr(13) ' --> 05 COMUNICAÇÕES FE
    SQL = SQL + "                '3301'," + Chr(13) ' --> 05 COMUNICAÇÕES EX
    SQL = SQL + "                '1351','1352','1353','1354','1355','1356','1357','1358','1359','1360','1931','1932'," + Chr(13) ' --> 06 TRANSPORTES NE
    SQL = SQL + "                '2351','2352','2353','2354','2355','2356','2931','2932'," + Chr(13) ' --> 06 TRANSPORTES FE
    SQL = SQL + "                '3351','3352','3353','3354','3355','3356'," + Chr(13) ' --> 06 TRANSPORTES EX
    SQL = SQL + "                '1128','1406','1407','1414','1415','1505','1506','1551','1552','1553','1554','1555'," + Chr(13)
    SQL = SQL + "                '1556','1557','1601','1602','1603','1604','1605','1663','1664','1901','1902','1903'," + Chr(13)
    SQL = SQL + "                '1904','1905','1906','1907','1908','1909','1910','1911','1912','1913','1914','1915'," + Chr(13)
    SQL = SQL + "                '1916','1917','1918','1919','1920','1921','1922','1923','1924','1925','1926','1933'," + Chr(13)
    SQL = SQL + "                '1934','1935','1936','1937','1938','1939','1940','1941','1942','1943','1944','1945'," + Chr(13)
    SQL = SQL + "                '1946','1947','1948','1949'," + Chr(13) ' --> 07 OUTRAS NE
    SQL = SQL + "                '2128','2406','2407','2414','2415','2505','2506','2551','2552','2553','2554','2555'," + Chr(13)
    SQL = SQL + "                '2556','2557','2603','2663','2664','2901','2902','2903','2904','2905','2906','2907'," + Chr(13)
    SQL = SQL + "                '2908','2909','2910','2911','2912','2913','2914','2915','2916','2917','2918','2919'," + Chr(13)
    SQL = SQL + "                '2920','2921','2922','2923','2924','2925','2926','2933','2934','2935','2936','2937'," + Chr(13)
    SQL = SQL + "                '2938','2939','2940','2941','2942','2943','2944','2945','2946','2947','2948','2949'," + Chr(13) ' --> 07 OUTRAS FE
    SQL = SQL + "                '3128','3551','3552','3553','3554','3555','3556','3930','3949'" + Chr(13) ' --> 07 OUTRAS EX
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("5-NÃO INCIDÊNCIA") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '1101','1102','1126','1401','1403','1501','1651','1653'," + Chr(13) ' --> 01 COMPRAS NE
    SQL = SQL + "                '2101','2102','2103','2104','2105','2106','2107','2108','2109','2110','2111','2112'," + Chr(13)
    SQL = SQL + "                '2113','2114','2115','2116','2117','2118','2119','2120','2121','2122','2123','2124'," + Chr(13)
    SQL = SQL + "                '2125','2126','2401','2403','2501','2651','2653'," + Chr(13) ' --> 01 COMPRAS FE
    SQL = SQL + "                '3101','3102','3103','3104','3105','3106','3107','3108','3109','3110','3111','3112'," + Chr(13)
    SQL = SQL + "                '3113','3114','3115','3116','3117','3118','3119','3120','3121','3122','3123','3124'," + Chr(13)
    SQL = SQL + "                '3125','3126','3127','3651','3652','3653'," + Chr(13) ' --> 01 COMPRAS EX
    SQL = SQL + "                '1151','1152','1154','1408','1409','1451','1452','1658','1659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS NE
    SQL = SQL + "                '2151','2152','2153','2154','2408','2409','2658','2659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS FE
    SQL = SQL + "                '1201','1202','1209','1410','1411','1503','1504','1660','1662'," + Chr(13) ' --> 03 DEVOLUÇÕES NE
    SQL = SQL + "                '2201','2202','2203','2204','2205','2206','2207','2208','2209'," + Chr(13)
    SQL = SQL + "                '2410','2411','2503','2504','2660','2661','2662'," + Chr(13) ' --> 03 DEVOLUÇÕES FE
    SQL = SQL + "                '3201','3202','3203','3204','3205','3206','3207','3208','3209','3410','3411','3503'," + Chr(13) ' --> 03 DEVOLUÇÕES EX
    SQL = SQL + "                '1251','1252','1253','1254','1255','1256','1257'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA NE
    SQL = SQL + "                '2251','2252','2253','2254','2255','2256','2257'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA FE
    SQL = SQL + "                '3251'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA FE
    SQL = SQL + "                '1301','1302','1303','1304','1305','1306'," + Chr(13) ' --> 05 COMUNICAÇÕES NE
    SQL = SQL + "                '2301','2302','2303','2304','2305','2306'," + Chr(13) ' --> 05 COMUNICAÇÕES FE
    SQL = SQL + "                '3301'," + Chr(13) ' --> 05 COMUNICAÇÕES EX
    SQL = SQL + "                '1351','1352','1353','1354','1355','1356','1357','1358','1359','1360','1931','1932'," + Chr(13) ' --> 06 TRANSPORTES NE
    SQL = SQL + "                '2351','2352','2353','2354','2355','2356','2931','2932'," + Chr(13) ' --> 06 TRANSPORTES FE
    SQL = SQL + "                '3351','3352','3353','3354','3355','3356'," + Chr(13) ' --> 06 TRANSPORTES EX
    SQL = SQL + "                '1128','1406','1407','1414','1415','1505','1506','1551','1552','1553','1554','1555'," + Chr(13)
    SQL = SQL + "                '1556','1557','1601','1602','1603','1604','1605','1663','1664','1901','1902','1903'," + Chr(13)
    SQL = SQL + "                '1904','1905','1906','1907','1908','1909','1910','1911','1912','1913','1914','1915'," + Chr(13)
    SQL = SQL + "                '1916','1917','1918','1919','1920','1921','1922','1923','1924','1925','1926','1933'," + Chr(13)
    SQL = SQL + "                '1934','1935','1936','1937','1938','1939','1940','1941','1942','1943','1944','1945'," + Chr(13)
    SQL = SQL + "                '1946','1947','1948','1949'," + Chr(13) ' --> 07 OUTRAS NE
    SQL = SQL + "                '2128','2406','2407','2414','2415','2505','2506','2551','2552','2553','2554','2555'," + Chr(13)
    SQL = SQL + "                '2556','2557','2603','2663','2664','2901','2902','2903','2904','2905','2906','2907'," + Chr(13)
    SQL = SQL + "                '2908','2909','2910','2911','2912','2913','2914','2915','2916','2917','2918','2919'," + Chr(13)
    SQL = SQL + "                '2920','2921','2922','2923','2924','2925','2926','2933','2934','2935','2936','2937'," + Chr(13)
    SQL = SQL + "                '2938','2939','2940','2941','2942','2943','2944','2945','2946','2947','2948','2949'," + Chr(13) ' --> 07 OUTRAS FE
    SQL = SQL + "                '3128','3551','3552','3553','3554','3555','3556','3930','3949'" + Chr(13) ' --> 07 OUTRAS EX
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("6-OUTRAS") + " ," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(OutrasIcms) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM((OutrasIcms+IMPOSTOIPI) ),0)AS Entrada," + Chr(13)
    'SQL = SQL + " SUM(0) AS Saida" + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '1101','1102','1126','1401','1403','1501','1651','1653'," + Chr(13) ' --> 01 COMPRAS NE
    SQL = SQL + "                '2101','2102','2103','2104','2105','2106','2107','2108','2109','2110','2111','2112'," + Chr(13)
    SQL = SQL + "                '2113','2114','2115','2116','2117','2118','2119','2120','2121','2122','2123','2124'," + Chr(13)
    SQL = SQL + "                '2125','2126','2401','2403','2501','2651','2653'," + Chr(13) ' --> 01 COMPRAS FE
    SQL = SQL + "                '3101','3102','3103','3104','3105','3106','3107','3108','3109','3110','3111','3112'," + Chr(13)
    SQL = SQL + "                '3113','3114','3115','3116','3117','3118','3119','3120','3121','3122','3123','3124'," + Chr(13)
    SQL = SQL + "                '3125','3126','3127','3651','3652','3653'," + Chr(13) ' --> 01 COMPRAS EX
    SQL = SQL + "                '1151','1152','1154','1408','1409','1451','1452','1658','1659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS NE
    SQL = SQL + "                '2151','2152','2153','2154','2408','2409','2658','2659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS FE
    SQL = SQL + "                '1201','1202','1209','1410','1411','1503','1504','1660','1662'," + Chr(13) ' --> 03 DEVOLUÇÕES NE
    SQL = SQL + "                '2201','2202','2203','2204','2205','2206','2207','2208','2209'," + Chr(13)
    SQL = SQL + "                '2410','2411','2503','2504','2660','2661','2662'," + Chr(13) ' --> 03 DEVOLUÇÕES FE
    SQL = SQL + "                '3201','3202','3203','3204','3205','3206','3207','3208','3209','3410','3411','3503'," + Chr(13) ' --> 03 DEVOLUÇÕES EX
    SQL = SQL + "                '1251','1252','1253','1254','1255','1256','1257'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA NE
    SQL = SQL + "                '2251','2252','2253','2254','2255','2256','2257'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA FE
    SQL = SQL + "                '3251'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA FE
    SQL = SQL + "                '1301','1302','1303','1304','1305','1306'," + Chr(13) ' --> 05 COMUNICAÇÕES NE
    SQL = SQL + "                '2301','2302','2303','2304','2305','2306'," + Chr(13) ' --> 05 COMUNICAÇÕES FE
    SQL = SQL + "                '3301'," + Chr(13) ' --> 05 COMUNICAÇÕES EX
    SQL = SQL + "                '1351','1352','1353','1354','1355','1356','1357','1358','1359','1360','1931','1932'," + Chr(13) ' --> 06 TRANSPORTES NE
    SQL = SQL + "                '2351','2352','2353','2354','2355','2356','2931','2932'," + Chr(13) ' --> 06 TRANSPORTES FE
    SQL = SQL + "                '3351','3352','3353','3354','3355','3356'," + Chr(13) ' --> 06 TRANSPORTES EX
    SQL = SQL + "                '1128','1406','1407','1414','1415','1505','1506','1551','1552','1553','1554','1555'," + Chr(13)
    SQL = SQL + "                '1556','1557','1601','1602','1603','1604','1605','1663','1664','1901','1902','1903'," + Chr(13)
    SQL = SQL + "                '1904','1905','1906','1907','1908','1909','1910','1911','1912','1913','1914','1915'," + Chr(13)
    SQL = SQL + "                '1916','1917','1918','1919','1920','1921','1922','1923','1924','1925','1926','1933'," + Chr(13)
    SQL = SQL + "                '1934','1935','1936','1937','1938','1939','1940','1941','1942','1943','1944','1945'," + Chr(13)
    SQL = SQL + "                '1946','1947','1948','1949'," + Chr(13) ' --> 07 OUTRAS NE
    SQL = SQL + "                '2128','2406','2407','2414','2415','2505','2506','2551','2552','2553','2554','2555'," + Chr(13)
    SQL = SQL + "                '2556','2557','2603','2663','2664','2901','2902','2903','2904','2905','2906','2907'," + Chr(13)
    SQL = SQL + "                '2908','2909','2910','2911','2912','2913','2914','2915','2916','2917','2918','2919'," + Chr(13)
    SQL = SQL + "                '2920','2921','2922','2923','2924','2925','2926','2933','2934','2935','2936','2937'," + Chr(13)
    SQL = SQL + "                '2938','2939','2940','2941','2942','2943','2944','2945','2946','2947','2948','2949'," + Chr(13) ' --> 07 OUTRAS FE
    SQL = SQL + "                '3128','3551','3552','3553','3554','3555','3556','3930','3949'" + Chr(13) ' --> 07 OUTRAS EX
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Vendas VAF ..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("1-SUBSTITUIÇÃO TRIBUTÁRIA") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(IcmsSt),0)AS Saida" + Chr(13)
    SQL = SQL + " FROM LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '5101','5102','5103','5104','5105','5106','5107','5108','5109','5110','5111','5112'," + Chr(13)
    SQL = SQL + "                '5113','5114','5115','5116','5117','5118','5119','5120','5121','5122','5123','5124'," + Chr(13)
    SQL = SQL + "                '5125','5401','5402','5403','5404','5405','5501','5502','5651','5652','5653','5654'," + Chr(13)
    SQL = SQL + "                '5655','5656','5667'," + Chr(13) ' --> 01 VENDAS NE
    SQL = SQL + "                '6101','6102','6103','6104','6105','6106','6107','6108','6109','6110','6111','6112'," + Chr(13)
    SQL = SQL + "                '6113','6114','6115','6116','6117','6118','6119','6120','6121','6122','6123','6124'," + Chr(13)
    SQL = SQL + "                '6125','6401','6402','6403','6404','6501','6502','6651','6652','6653','6654','6655'," + Chr(13)
    SQL = SQL + "                '6656','6667'," + Chr(13) ' --> 01 VENDAS FE
    SQL = SQL + "                '7101','7102','7103','7104','7105','7106','7107','7108','7109','7110','7111','7112'," + Chr(13)
    SQL = SQL + "                '7113','7114','7115','7116','7117','7118','7119','7120','7121','7122','7123','7124'," + Chr(13)
    SQL = SQL + "                '7125','7126','7127','7501','7651','7654','7667'," + Chr(13) ' --> 01 VENDAS EX
    SQL = SQL + "                '5151','5152','5153','5154','5155','5156','5408','5409','5451','5658','5659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS NE
    SQL = SQL + "                '6151','6152','6153','6154','6155','6156','6408','6409','6658','6659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS FE
    SQL = SQL + "                '5201','5202','5203','5204','5205','5206','5207','5208','5209','5410','5411','5503'," + Chr(13)
    SQL = SQL + "                '5660','5661','5662'," + Chr(13) ' --> 03 DEVOLUÇÕES NE
    SQL = SQL + "                '6201','6202','6203','6204','6205','6206','6207','6208','6209','6410','6411','6503'," + Chr(13)
    SQL = SQL + "                '6660','6661','6662'," + Chr(13) ' --> 03 DEVOLUÇÕES FE
    SQL = SQL + "                '7201','7202','7203','7204','7205','7206','7207','7211'," + Chr(13) ' --> 03 DEVOLUÇÕES EX
    SQL = SQL + "                '5251','5252','5253','5254','5255','5256','5257','5258'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA NE
    SQL = SQL + "                '6251','6252','6253','6254','6255','6256','6257','6258'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA FE
    SQL = SQL + "                '7251'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA EX
    SQL = SQL + "                '5301','5302','5303','5304','5305','5306','5307'," + Chr(13) ' --> 05 COMUNICAÇÕES NE
    SQL = SQL + "                '6301','6302','6303','6304','6305','6306','6307'," + Chr(13) ' --> 05 COMUNICAÇÕES FE
    SQL = SQL + "                '7301'," + Chr(13) ' --> 05 COMUNICAÇÕES EX
    SQL = SQL + "                '5351','5352','5353','5354','5355','5356','5357','5358','5359','5360','5931','5932'," + Chr(13) ' --> 06 TRANSPORTES NE
    SQL = SQL + "                '6351','6352','6353','6354','6355','6356','6357','6358','6359','6360','6931','6932'," + Chr(13) ' --> 06 TRANSPORTES FE
    SQL = SQL + "                '7358'," + Chr(13) ' --> 06 TRANSPORTES EX
    SQL = SQL + "                '5210','5412','5413','5414','5415','5504','5505','5551','5552','5553','5554','5555'," + Chr(13)
    SQL = SQL + "                '5556','5557','5601','5602','5603','5604','5605','5606','5657','5663','5664','5665'," + Chr(13)
    SQL = SQL + "                '5666','5901','5902','5903','5904','5905','5906','5907','5908','5909','5910','5911'," + Chr(13)
    SQL = SQL + "                '5912','5913','5914','5915','5916','5917','5918','5919','5920','5921','5922','5923'," + Chr(13)
    SQL = SQL + "                '5924','5925','5926','5927','5928','5929','5933','5934','5935','5936','5937','5938'," + Chr(13)
    SQL = SQL + "                '5939','5940','5941','5942','5943','5944','5945','5946','5947','5948','5949'," + Chr(13) ' --> 07 OUTRAS NE
    SQL = SQL + "                '6210','6412','6413','6414','6415','6504','6551','6552','6553','6554','6555','6556'," + Chr(13)
    SQL = SQL + "                '6557','6603','6657','6663','6664','6665','6666','6901','6902','6903','6904','6905'," + Chr(13)
    SQL = SQL + "                '6906','6907','6908','6909','6910','6911','6912','6913','6914','6915','6916','6917'," + Chr(13)
    SQL = SQL + "                '6918','6919','6920','6921','6922','6923','6924','6925','6926','6927','6928','6929'," + Chr(13)
    SQL = SQL + "                '6933','6934','6935','6936','6937','6938','6939','6940','6941','6942','6943','6944'," + Chr(13)
    SQL = SQL + "                '6945','6946','6947','6948','6949'," + Chr(13) ' --> 07 OUTRAS FE
    SQL = SQL + "                '7210','7551','7553','7554','7555','7556','7930','7949'" + Chr(13) ' --> 07 OUTRAS EX
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("2-DIFERIMENTO") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '5101','5102','5103','5104','5105','5106','5107','5108','5109','5110','5111','5112'," + Chr(13)
    SQL = SQL + "                '5113','5114','5115','5116','5117','5118','5119','5120','5121','5122','5123','5124'," + Chr(13)
    SQL = SQL + "                '5125','5401','5402','5403','5404','5405','5501','5502','5651','5652','5653','5654'," + Chr(13)
    SQL = SQL + "                '5655','5656','5667'," + Chr(13) ' --> 01 VENDAS NE
    SQL = SQL + "                '6101','6102','6103','6104','6105','6106','6107','6108','6109','6110','6111','6112'," + Chr(13)
    SQL = SQL + "                '6113','6114','6115','6116','6117','6118','6119','6120','6121','6122','6123','6124'," + Chr(13)
    SQL = SQL + "                '6125','6401','6402','6403','6404','6501','6502','6651','6652','6653','6654','6655'," + Chr(13)
    SQL = SQL + "                '6656','6667'," + Chr(13) ' --> 01 VENDAS FE
    SQL = SQL + "                '7101','7102','7103','7104','7105','7106','7107','7108','7109','7110','7111','7112'," + Chr(13)
    SQL = SQL + "                '7113','7114','7115','7116','7117','7118','7119','7120','7121','7122','7123','7124'," + Chr(13)
    SQL = SQL + "                '7125','7126','7127','7501','7651','7654','7667'," + Chr(13) ' --> 01 VENDAS EX
    SQL = SQL + "                '5151','5152','5153','5154','5155','5156','5408','5409','5451','5658','5659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS NE
    SQL = SQL + "                '6151','6152','6153','6154','6155','6156','6408','6409','6658','6659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS FE
    SQL = SQL + "                '5201','5202','5203','5204','5205','5206','5207','5208','5209','5410','5411','5503'," + Chr(13)
    SQL = SQL + "                '5660','5661','5662'," + Chr(13) ' --> 03 DEVOLUÇÕES NE
    SQL = SQL + "                '6201','6202','6203','6204','6205','6206','6207','6208','6209','6410','6411','6503'," + Chr(13)
    SQL = SQL + "                '6660','6661','6662'," + Chr(13) ' --> 03 DEVOLUÇÕES FE
    SQL = SQL + "                '7201','7202','7203','7204','7205','7206','7207','7211'," + Chr(13) ' --> 03 DEVOLUÇÕES EX
    SQL = SQL + "                '5251','5252','5253','5254','5255','5256','5257','5258'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA NE
    SQL = SQL + "                '6251','6252','6253','6254','6255','6256','6257','6258'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA FE
    SQL = SQL + "                '7251'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA EX
    SQL = SQL + "                '5301','5302','5303','5304','5305','5306','5307'," + Chr(13) ' --> 05 COMUNICAÇÕES NE
    SQL = SQL + "                '6301','6302','6303','6304','6305','6306','6307'," + Chr(13) ' --> 05 COMUNICAÇÕES FE
    SQL = SQL + "                '7301'," + Chr(13) ' --> 05 COMUNICAÇÕES EX
    SQL = SQL + "                '5351','5352','5353','5354','5355','5356','5357','5358','5359','5360','5931','5932'," + Chr(13) ' --> 06 TRANSPORTES NE
    SQL = SQL + "                '6351','6352','6353','6354','6355','6356','6357','6358','6359','6360','6931','6932'," + Chr(13) ' --> 06 TRANSPORTES FE
    SQL = SQL + "                '7358'," + Chr(13) ' --> 06 TRANSPORTES EX
    SQL = SQL + "                '5210','5412','5413','5414','5415','5504','5505','5551','5552','5553','5554','5555'," + Chr(13)
    SQL = SQL + "                '5556','5557','5601','5602','5603','5604','5605','5606','5657','5663','5664','5665'," + Chr(13)
    SQL = SQL + "                '5666','5901','5902','5903','5904','5905','5906','5907','5908','5909','5910','5911'," + Chr(13)
    SQL = SQL + "                '5912','5913','5914','5915','5916','5917','5918','5919','5920','5921','5922','5923'," + Chr(13)
    SQL = SQL + "                '5924','5925','5926','5927','5928','5929','5933','5934','5935','5936','5937','5938'," + Chr(13)
    SQL = SQL + "                '5939','5940','5941','5942','5943','5944','5945','5946','5947','5948','5949'," + Chr(13) ' --> 07 OUTRAS NE
    SQL = SQL + "                '6210','6412','6413','6414','6415','6504','6551','6552','6553','6554','6555','6556'," + Chr(13)
    SQL = SQL + "                '6557','6603','6657','6663','6664','6665','6666','6901','6902','6903','6904','6905'," + Chr(13)
    SQL = SQL + "                '6906','6907','6908','6909','6910','6911','6912','6913','6914','6915','6916','6917'," + Chr(13)
    SQL = SQL + "                '6918','6919','6920','6921','6922','6923','6924','6925','6926','6927','6928','6929'," + Chr(13)
    SQL = SQL + "                '6933','6934','6935','6936','6937','6938','6939','6940','6941','6942','6943','6944'," + Chr(13)
    SQL = SQL + "                '6945','6946','6947','6948','6949'," + Chr(13) ' --> 07 OUTRAS FE
    SQL = SQL + "                '7210','7551','7553','7554','7555','7556','7930','7949'" + Chr(13) ' --> 07 OUTRAS EX
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("3-SUSPENSÃO") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '5101','5102','5103','5104','5105','5106','5107','5108','5109','5110','5111','5112'," + Chr(13)
    SQL = SQL + "                '5113','5114','5115','5116','5117','5118','5119','5120','5121','5122','5123','5124'," + Chr(13)
    SQL = SQL + "                '5125','5401','5402','5403','5404','5405','5501','5502','5651','5652','5653','5654'," + Chr(13)
    SQL = SQL + "                '5655','5656','5667'," + Chr(13) ' --> 01 VENDAS NE
    SQL = SQL + "                '6101','6102','6103','6104','6105','6106','6107','6108','6109','6110','6111','6112'," + Chr(13)
    SQL = SQL + "                '6113','6114','6115','6116','6117','6118','6119','6120','6121','6122','6123','6124'," + Chr(13)
    SQL = SQL + "                '6125','6401','6402','6403','6404','6501','6502','6651','6652','6653','6654','6655'," + Chr(13)
    SQL = SQL + "                '6656','6667'," + Chr(13) ' --> 01 VENDAS FE
    SQL = SQL + "                '7101','7102','7103','7104','7105','7106','7107','7108','7109','7110','7111','7112'," + Chr(13)
    SQL = SQL + "                '7113','7114','7115','7116','7117','7118','7119','7120','7121','7122','7123','7124'," + Chr(13)
    SQL = SQL + "                '7125','7126','7127','7501','7651','7654','7667'," + Chr(13) ' --> 01 VENDAS EX
    SQL = SQL + "                '5151','5152','5153','5154','5155','5156','5408','5409','5451','5658','5659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS NE
    SQL = SQL + "                '6151','6152','6153','6154','6155','6156','6408','6409','6658','6659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS FE
    SQL = SQL + "                '5201','5202','5203','5204','5205','5206','5207','5208','5209','5410','5411','5503'," + Chr(13)
    SQL = SQL + "                '5660','5661','5662'," + Chr(13) ' --> 03 DEVOLUÇÕES NE
    SQL = SQL + "                '6201','6202','6203','6204','6205','6206','6207','6208','6209','6410','6411','6503'," + Chr(13)
    SQL = SQL + "                '6660','6661','6662'," + Chr(13) ' --> 03 DEVOLUÇÕES FE
    SQL = SQL + "                '7201','7202','7203','7204','7205','7206','7207','7211'," + Chr(13) ' --> 03 DEVOLUÇÕES EX
    SQL = SQL + "                '5251','5252','5253','5254','5255','5256','5257','5258'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA NE
    SQL = SQL + "                '6251','6252','6253','6254','6255','6256','6257','6258'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA FE
    SQL = SQL + "                '7251'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA EX
    SQL = SQL + "                '5301','5302','5303','5304','5305','5306','5307'," + Chr(13) ' --> 05 COMUNICAÇÕES NE
    SQL = SQL + "                '6301','6302','6303','6304','6305','6306','6307'," + Chr(13) ' --> 05 COMUNICAÇÕES FE
    SQL = SQL + "                '7301'," + Chr(13) ' --> 05 COMUNICAÇÕES EX
    SQL = SQL + "                '5351','5352','5353','5354','5355','5356','5357','5358','5359','5360','5931','5932'," + Chr(13) ' --> 06 TRANSPORTES NE
    SQL = SQL + "                '6351','6352','6353','6354','6355','6356','6357','6358','6359','6360','6931','6932'," + Chr(13) ' --> 06 TRANSPORTES FE
    SQL = SQL + "                '7358'," + Chr(13) ' --> 06 TRANSPORTES EX
    SQL = SQL + "                '5210','5412','5413','5414','5415','5504','5505','5551','5552','5553','5554','5555'," + Chr(13)
    SQL = SQL + "                '5556','5557','5601','5602','5603','5604','5605','5606','5657','5663','5664','5665'," + Chr(13)
    SQL = SQL + "                '5666','5901','5902','5903','5904','5905','5906','5907','5908','5909','5910','5911'," + Chr(13)
    SQL = SQL + "                '5912','5913','5914','5915','5916','5917','5918','5919','5920','5921','5922','5923'," + Chr(13)
    SQL = SQL + "                '5924','5925','5926','5927','5928','5929','5933','5934','5935','5936','5937','5938'," + Chr(13)
    SQL = SQL + "                '5939','5940','5941','5942','5943','5944','5945','5946','5947','5948','5949'," + Chr(13) ' --> 07 OUTRAS NE
    SQL = SQL + "                '6210','6412','6413','6414','6415','6504','6551','6552','6553','6554','6555','6556'," + Chr(13)
    SQL = SQL + "                '6557','6603','6657','6663','6664','6665','6666','6901','6902','6903','6904','6905'," + Chr(13)
    SQL = SQL + "                '6906','6907','6908','6909','6910','6911','6912','6913','6914','6915','6916','6917'," + Chr(13)
    SQL = SQL + "                '6918','6919','6920','6921','6922','6923','6924','6925','6926','6927','6928','6929'," + Chr(13)
    SQL = SQL + "                '6933','6934','6935','6936','6937','6938','6939','6940','6941','6942','6943','6944'," + Chr(13)
    SQL = SQL + "                '6945','6946','6947','6948','6949'," + Chr(13) ' --> 07 OUTRAS FE
    SQL = SQL + "                '7210','7551','7553','7554','7555','7556','7930','7949'" + Chr(13) ' --> 07 OUTRAS EX
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("4-ISENÇÃO") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM((IsentasIcms) ),0)AS Saida" + Chr(13)
    SQL = SQL + " FROM LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '5101','5102','5103','5104','5105','5106','5107','5108','5109','5110','5111','5112'," + Chr(13)
    SQL = SQL + "                '5113','5114','5115','5116','5117','5118','5119','5120','5121','5122','5123','5124'," + Chr(13)
    SQL = SQL + "                '5125','5401','5402','5403','5404','5405','5501','5502','5651','5652','5653','5654'," + Chr(13)
    SQL = SQL + "                '5655','5656','5667'," + Chr(13) ' --> 01 VENDAS NE
    SQL = SQL + "                '6101','6102','6103','6104','6105','6106','6107','6108','6109','6110','6111','6112'," + Chr(13)
    SQL = SQL + "                '6113','6114','6115','6116','6117','6118','6119','6120','6121','6122','6123','6124'," + Chr(13)
    SQL = SQL + "                '6125','6401','6402','6403','6404','6501','6502','6651','6652','6653','6654','6655'," + Chr(13)
    SQL = SQL + "                '6656','6667'," + Chr(13) ' --> 01 VENDAS FE
    SQL = SQL + "                '7101','7102','7103','7104','7105','7106','7107','7108','7109','7110','7111','7112'," + Chr(13)
    SQL = SQL + "                '7113','7114','7115','7116','7117','7118','7119','7120','7121','7122','7123','7124'," + Chr(13)
    SQL = SQL + "                '7125','7126','7127','7501','7651','7654','7667'," + Chr(13) ' --> 01 VENDAS EX
    SQL = SQL + "                '5151','5152','5153','5154','5155','5156','5408','5409','5451','5658','5659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS NE
    SQL = SQL + "                '6151','6152','6153','6154','6155','6156','6408','6409','6658','6659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS FE
    SQL = SQL + "                '5201','5202','5203','5204','5205','5206','5207','5208','5209','5410','5411','5503'," + Chr(13)
    SQL = SQL + "                '5660','5661','5662'," + Chr(13) ' --> 03 DEVOLUÇÕES NE
    SQL = SQL + "                '6201','6202','6203','6204','6205','6206','6207','6208','6209','6410','6411','6503'," + Chr(13)
    SQL = SQL + "                '6660','6661','6662'," + Chr(13) ' --> 03 DEVOLUÇÕES FE
    SQL = SQL + "                '7201','7202','7203','7204','7205','7206','7207','7211'," + Chr(13) ' --> 03 DEVOLUÇÕES EX
    SQL = SQL + "                '5251','5252','5253','5254','5255','5256','5257','5258'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA NE
    SQL = SQL + "                '6251','6252','6253','6254','6255','6256','6257','6258'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA FE
    SQL = SQL + "                '7251'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA EX
    SQL = SQL + "                '5301','5302','5303','5304','5305','5306','5307'," + Chr(13) ' --> 05 COMUNICAÇÕES NE
    SQL = SQL + "                '6301','6302','6303','6304','6305','6306','6307'," + Chr(13) ' --> 05 COMUNICAÇÕES FE
    SQL = SQL + "                '7301'," + Chr(13) ' --> 05 COMUNICAÇÕES EX
    SQL = SQL + "                '5351','5352','5353','5354','5355','5356','5357','5358','5359','5360','5931','5932'," + Chr(13) ' --> 06 TRANSPORTES NE
    SQL = SQL + "                '6351','6352','6353','6354','6355','6356','6357','6358','6359','6360','6931','6932'," + Chr(13) ' --> 06 TRANSPORTES FE
    SQL = SQL + "                '7358'," + Chr(13) ' --> 06 TRANSPORTES EX
    SQL = SQL + "                '5210','5412','5413','5414','5415','5504','5505','5551','5552','5553','5554','5555'," + Chr(13)
    SQL = SQL + "                '5556','5557','5601','5602','5603','5604','5605','5606','5657','5663','5664','5665'," + Chr(13)
    SQL = SQL + "                '5666','5901','5902','5903','5904','5905','5906','5907','5908','5909','5910','5911'," + Chr(13)
    SQL = SQL + "                '5912','5913','5914','5915','5916','5917','5918','5919','5920','5921','5922','5923'," + Chr(13)
    SQL = SQL + "                '5924','5925','5926','5927','5928','5929','5933','5934','5935','5936','5937','5938'," + Chr(13)
    SQL = SQL + "                '5939','5940','5941','5942','5943','5944','5945','5946','5947','5948','5949'," + Chr(13) ' --> 07 OUTRAS NE
    SQL = SQL + "                '6210','6412','6413','6414','6415','6504','6551','6552','6553','6554','6555','6556'," + Chr(13)
    SQL = SQL + "                '6557','6603','6657','6663','6664','6665','6666','6901','6902','6903','6904','6905'," + Chr(13)
    SQL = SQL + "                '6906','6907','6908','6909','6910','6911','6912','6913','6914','6915','6916','6917'," + Chr(13)
    SQL = SQL + "                '6918','6919','6920','6921','6922','6923','6924','6925','6926','6927','6928','6929'," + Chr(13)
    SQL = SQL + "                '6933','6934','6935','6936','6937','6938','6939','6940','6941','6942','6943','6944'," + Chr(13)
    SQL = SQL + "                '6945','6946','6947','6948','6949'," + Chr(13) ' --> 07 OUTRAS FE
    SQL = SQL + "                '7210','7551','7553','7554','7555','7556','7930','7949'" + Chr(13) ' --> 07 OUTRAS EX
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("5-NÃO INCIDÊNCIA") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '5101','5102','5103','5104','5105','5106','5107','5108','5109','5110','5111','5112'," + Chr(13)
    SQL = SQL + "                '5113','5114','5115','5116','5117','5118','5119','5120','5121','5122','5123','5124'," + Chr(13)
    SQL = SQL + "                '5125','5401','5402','5403','5404','5405','5501','5502','5651','5652','5653','5654'," + Chr(13)
    SQL = SQL + "                '5655','5656','5667'," + Chr(13) ' --> 01 VENDAS NE
    SQL = SQL + "                '6101','6102','6103','6104','6105','6106','6107','6108','6109','6110','6111','6112'," + Chr(13)
    SQL = SQL + "                '6113','6114','6115','6116','6117','6118','6119','6120','6121','6122','6123','6124'," + Chr(13)
    SQL = SQL + "                '6125','6401','6402','6403','6404','6501','6502','6651','6652','6653','6654','6655'," + Chr(13)
    SQL = SQL + "                '6656','6667'," + Chr(13) ' --> 01 VENDAS FE
    SQL = SQL + "                '7101','7102','7103','7104','7105','7106','7107','7108','7109','7110','7111','7112'," + Chr(13)
    SQL = SQL + "                '7113','7114','7115','7116','7117','7118','7119','7120','7121','7122','7123','7124'," + Chr(13)
    SQL = SQL + "                '7125','7126','7127','7501','7651','7654','7667'," + Chr(13) ' --> 01 VENDAS EX
    SQL = SQL + "                '5151','5152','5153','5154','5155','5156','5408','5409','5451','5658','5659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS NE
    SQL = SQL + "                '6151','6152','6153','6154','6155','6156','6408','6409','6658','6659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS FE
    SQL = SQL + "                '5201','5202','5203','5204','5205','5206','5207','5208','5209','5410','5411','5503'," + Chr(13)
    SQL = SQL + "                '5660','5661','5662'," + Chr(13) ' --> 03 DEVOLUÇÕES NE
    SQL = SQL + "                '6201','6202','6203','6204','6205','6206','6207','6208','6209','6410','6411','6503'," + Chr(13)
    SQL = SQL + "                '6660','6661','6662'," + Chr(13) ' --> 03 DEVOLUÇÕES FE
    SQL = SQL + "                '7201','7202','7203','7204','7205','7206','7207','7211'," + Chr(13) ' --> 03 DEVOLUÇÕES EX
    SQL = SQL + "                '5251','5252','5253','5254','5255','5256','5257','5258'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA NE
    SQL = SQL + "                '6251','6252','6253','6254','6255','6256','6257','6258'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA FE
    SQL = SQL + "                '7251'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA EX
    SQL = SQL + "                '5301','5302','5303','5304','5305','5306','5307'," + Chr(13) ' --> 05 COMUNICAÇÕES NE
    SQL = SQL + "                '6301','6302','6303','6304','6305','6306','6307'," + Chr(13) ' --> 05 COMUNICAÇÕES FE
    SQL = SQL + "                '7301'," + Chr(13) ' --> 05 COMUNICAÇÕES EX
    SQL = SQL + "                '5351','5352','5353','5354','5355','5356','5357','5358','5359','5360','5931','5932'," + Chr(13) ' --> 06 TRANSPORTES NE
    SQL = SQL + "                '6351','6352','6353','6354','6355','6356','6357','6358','6359','6360','6931','6932'," + Chr(13) ' --> 06 TRANSPORTES FE
    SQL = SQL + "                '7358'," + Chr(13) ' --> 06 TRANSPORTES EX
    SQL = SQL + "                '5210','5412','5413','5414','5415','5504','5505','5551','5552','5553','5554','5555'," + Chr(13)
    SQL = SQL + "                '5556','5557','5601','5602','5603','5604','5605','5606','5657','5663','5664','5665'," + Chr(13)
    SQL = SQL + "                '5666','5901','5902','5903','5904','5905','5906','5907','5908','5909','5910','5911'," + Chr(13)
    SQL = SQL + "                '5912','5913','5914','5915','5916','5917','5918','5919','5920','5921','5922','5923'," + Chr(13)
    SQL = SQL + "                '5924','5925','5926','5927','5928','5929','5933','5934','5935','5936','5937','5938'," + Chr(13)
    SQL = SQL + "                '5939','5940','5941','5942','5943','5944','5945','5946','5947','5948','5949'," + Chr(13) ' --> 07 OUTRAS NE
    SQL = SQL + "                '6210','6412','6413','6414','6415','6504','6551','6552','6553','6554','6555','6556'," + Chr(13)
    SQL = SQL + "                '6557','6603','6657','6663','6664','6665','6666','6901','6902','6903','6904','6905'," + Chr(13)
    SQL = SQL + "                '6906','6907','6908','6909','6910','6911','6912','6913','6914','6915','6916','6917'," + Chr(13)
    SQL = SQL + "                '6918','6919','6920','6921','6922','6923','6924','6925','6926','6927','6928','6929'," + Chr(13)
    SQL = SQL + "                '6933','6934','6935','6936','6937','6938','6939','6940','6941','6942','6943','6944'," + Chr(13)
    SQL = SQL + "                '6945','6946','6947','6948','6949'," + Chr(13) ' --> 07 OUTRAS FE
    SQL = SQL + "                '7210','7551','7553','7554','7555','7556','7930','7949'" + Chr(13) ' --> 07 OUTRAS EX
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("6-OUTRAS") + " ," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM((OutrasIcms+IMPOSTOIPI) ),0)AS Saida" + Chr(13)
    SQL = SQL + " FROM LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '5101','5102','5103','5104','5105','5106','5107','5108','5109','5110','5111','5112'," + Chr(13)
    SQL = SQL + "                '5113','5114','5115','5116','5117','5118','5119','5120','5121','5122','5123','5124'," + Chr(13)
    SQL = SQL + "                '5125','5401','5402','5403','5404','5405','5501','5502','5651','5652','5653','5654'," + Chr(13)
    SQL = SQL + "                '5655','5656','5667'," + Chr(13) ' --> 01 VENDAS NE
    SQL = SQL + "                '6101','6102','6103','6104','6105','6106','6107','6108','6109','6110','6111','6112'," + Chr(13)
    SQL = SQL + "                '6113','6114','6115','6116','6117','6118','6119','6120','6121','6122','6123','6124'," + Chr(13)
    SQL = SQL + "                '6125','6401','6402','6403','6404','6501','6502','6651','6652','6653','6654','6655'," + Chr(13)
    SQL = SQL + "                '6656','6667'," + Chr(13) ' --> 01 VENDAS FE
    SQL = SQL + "                '7101','7102','7103','7104','7105','7106','7107','7108','7109','7110','7111','7112'," + Chr(13)
    SQL = SQL + "                '7113','7114','7115','7116','7117','7118','7119','7120','7121','7122','7123','7124'," + Chr(13)
    SQL = SQL + "                '7125','7126','7127','7501','7651','7654','7667'," + Chr(13) ' --> 01 VENDAS EX
    SQL = SQL + "                '5151','5152','5153','5154','5155','5156','5408','5409','5451','5658','5659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS NE
    SQL = SQL + "                '6151','6152','6153','6154','6155','6156','6408','6409','6658','6659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS FE
    SQL = SQL + "                '5201','5202','5203','5204','5205','5206','5207','5208','5209','5410','5411','5503'," + Chr(13)
    SQL = SQL + "                '5660','5661','5662'," + Chr(13) ' --> 03 DEVOLUÇÕES NE
    SQL = SQL + "                '6201','6202','6203','6204','6205','6206','6207','6208','6209','6410','6411','6503'," + Chr(13)
    SQL = SQL + "                '6660','6661','6662'," + Chr(13) ' --> 03 DEVOLUÇÕES FE
    SQL = SQL + "                '7201','7202','7203','7204','7205','7206','7207','7211'," + Chr(13) ' --> 03 DEVOLUÇÕES EX
    SQL = SQL + "                '5251','5252','5253','5254','5255','5256','5257','5258'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA NE
    SQL = SQL + "                '6251','6252','6253','6254','6255','6256','6257','6258'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA FE
    SQL = SQL + "                '7251'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA EX
    SQL = SQL + "                '5301','5302','5303','5304','5305','5306','5307'," + Chr(13) ' --> 05 COMUNICAÇÕES NE
    SQL = SQL + "                '6301','6302','6303','6304','6305','6306','6307'," + Chr(13) ' --> 05 COMUNICAÇÕES FE
    SQL = SQL + "                '7301'," + Chr(13) ' --> 05 COMUNICAÇÕES EX
    SQL = SQL + "                '5351','5352','5353','5354','5355','5356','5357','5358','5359','5360','5931','5932'," + Chr(13) ' --> 06 TRANSPORTES NE
    SQL = SQL + "                '6351','6352','6353','6354','6355','6356','6357','6358','6359','6360','6931','6932'," + Chr(13) ' --> 06 TRANSPORTES FE
    SQL = SQL + "                '7358'," + Chr(13) ' --> 06 TRANSPORTES EX
    SQL = SQL + "                '5210','5412','5413','5414','5415','5504','5505','5551','5552','5553','5554','5555'," + Chr(13)
    SQL = SQL + "                '5556','5557','5601','5602','5603','5604','5605','5606','5657','5663','5664','5665'," + Chr(13)
    SQL = SQL + "                '5666','5901','5902','5903','5904','5905','5906','5907','5908','5909','5910','5911'," + Chr(13)
    SQL = SQL + "                '5912','5913','5914','5915','5916','5917','5918','5919','5920','5921','5922','5923'," + Chr(13)
    SQL = SQL + "                '5924','5925','5926','5927','5928','5929','5933','5934','5935','5936','5937','5938'," + Chr(13)
    SQL = SQL + "                '5939','5940','5941','5942','5943','5944','5945','5946','5947','5948','5949'," + Chr(13) ' --> 07 OUTRAS NE
    SQL = SQL + "                '6210','6412','6413','6414','6415','6504','6551','6552','6553','6554','6555','6556'," + Chr(13)
    SQL = SQL + "                '6557','6603','6657','6663','6664','6665','6666','6901','6902','6903','6904','6905'," + Chr(13)
    SQL = SQL + "                '6906','6907','6908','6909','6910','6911','6912','6913','6914','6915','6916','6917'," + Chr(13)
    SQL = SQL + "                '6918','6919','6920','6921','6922','6923','6924','6925','6926','6927','6928','6929'," + Chr(13)
    SQL = SQL + "                '6933','6934','6935','6936','6937','6938','6939','6940','6941','6942','6943','6944'," + Chr(13)
    SQL = SQL + "                '6945','6946','6947','6948','6949'," + Chr(13) ' --> 07 OUTRAS FE
    SQL = SQL + "                '7210','7551','7553','7554','7555','7556','7930','7949'" + Chr(13) ' --> 07 OUTRAS EX
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
End Sub
Private Sub DamefVafEx()
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Criando Tabela Auxiliar VAF EXCLUSÕES..."
   '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_LivDamefVafExRel"
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " ("
    SQL = SQL + " Empresa                 VARCHAR2(2)  ," + Chr(13)
    SQL = SQL + " DataInicial             DATE  ," + Chr(13)
    SQL = SQL + " DataFinal               DATE  ," + Chr(13)
    SQL = SQL + " Descricao               VARCHAR2(65)  ," + Chr(13)
    SQL = SQL + " Entrada                 NUMBER(16,4) DEFAULT " + MSqlNum("0") + "," + Chr(13)
    SQL = SQL + " Saida                   NUMBER(16,4) DEFAULT " + MSqlNum("0") + ")" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '******************************************************************************************************************
    SQL = " CREATE INDEX LivDamefVafExRel ON " + "T" + UsuarioCodigo + "_LivDamefResRel (Empresa,EntSai,Especie) COMPUTE STATISTICS NOLOGGING"
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Compras VAF Exclusões ..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("01-PARCELA ICMS RETIDA POR ST") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(IcmsSt),0)AS Entrada," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(0) AS Saida" + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + "                '1101','1102','1126','1401','1403','1501','1651','1653'," + Chr(13) ' --> 01 COMPRAS NE
    'SQL = SQL + "                '2101','2102','2103','2104','2105','2106','2107','2108','2109','2110','2111','2112'," + Chr(13)
    'SQL = SQL + "                '2113','2114','2115','2116','2117','2118','2119','2120','2121','2122','2123','2124'," + Chr(13)
    'SQL = SQL + "                '2125','2126','2401','2403','2501','2651','2653'," + Chr(13) ' --> 01 COMPRAS FE
    'SQL = SQL + "                '3101','3102','3103','3104','3105','3106','3107','3108','3109','3110','3111','3112'," + Chr(13)
    'SQL = SQL + "                '3113','3114','3115','3116','3117','3118','3119','3120','3121','3122','3123','3124'," + Chr(13)
    'SQL = SQL + "                '3125','3126','3127','3651','3652','3653'," + Chr(13) ' --> 01 COMPRAS EX
    'SQL = SQL + "                '1151','1152','1154','1408','1409','1451','1452','1658','1659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS NE
    'SQL = SQL + "                '2151','2152','2153','2154','2408','2409','2658','2659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS FE
    'SQL = SQL + "                '1201','1202','1209','1410','1411','1503','1504','1660','1662'," + Chr(13) ' --> 03 DEVOLUÇÕES NE
    'SQL = SQL + "                '2201','2202','2203','2204','2205','2206','2207','2208','2209'," + Chr(13)
    'SQL = SQL + "                '2410','2411','2503','2504','2660','2661','2662'," + Chr(13) ' --> 03 DEVOLUÇÕES FE
    'SQL = SQL + "                '3201','3202','3203','3204','3205','3206','3207','3208','3209','3410','3411','3503'," + Chr(13) ' --> 03 DEVOLUÇÕES EX
    'SQL = SQL + "                '1251','1252','1253','1254','1255','1256','1257'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA NE
    'SQL = SQL + "                '2251','2252','2253','2254','2255','2256','2257'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA FE
    'SQL = SQL + "                '3251'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA FE
    'SQL = SQL + "                '1301','1302','1303','1304','1305','1306'," + Chr(13) ' --> 05 COMUNICAÇÕES NE
    'SQL = SQL + "                '2301','2302','2303','2304','2305','2306'," + Chr(13) ' --> 05 COMUNICAÇÕES FE
    'SQL = SQL + "                '3301'," + Chr(13) ' --> 05 COMUNICAÇÕES EX
    'SQL = SQL + "                '1351','1352','1353','1354','1355','1356','1357','1358','1359','1360','1931','1932'," + Chr(13) ' --> 06 TRANSPORTES NE
    'SQL = SQL + "                '2351','2352','2353','2354','2355','2356','2931','2932'," + Chr(13) ' --> 06 TRANSPORTES FE
    'SQL = SQL + "                '3351','3352','3353','3354','3355','3356'," + Chr(13) ' --> 06 TRANSPORTES EX
    'SQL = SQL + "                '1128','1406','1407','1414','1415','1505','1506','1551','1552','1553','1554','1555'," + Chr(13)
    'SQL = SQL + "                '1556','1557','1601','1602','1603','1604','1605','1663','1664','1901','1902','1903'," + Chr(13)
    'SQL = SQL + "                '1904','1905','1906','1907','1908','1909','1910','1911','1912','1913','1914','1915'," + Chr(13)
    'SQL = SQL + "                '1916','1917','1918','1919','1920','1921','1922','1923','1924','1925','1926','1933'," + Chr(13)
    'SQL = SQL + "                '1934','1935','1936','1937','1938','1939','1940','1941','1942','1943','1944','1945'," + Chr(13)
    'SQL = SQL + "                '1946','1947','1948','1949'," + Chr(13) ' --> 07 OUTRAS NE
    'SQL = SQL + "                '2128','2406','2407','2414','2415','2505','2506','2551','2552','2553','2554','2555'," + Chr(13)
    'SQL = SQL + "                '2556','2557','2603','2663','2664','2901','2902','2903','2904','2905','2906','2907'," + Chr(13)
    'SQL = SQL + "                '2908','2909','2910','2911','2912','2913','2914','2915','2916','2917','2918','2919'," + Chr(13)
    'SQL = SQL + "                '2920','2921','2922','2923','2924','2925','2926','2933','2934','2935','2936','2937'," + Chr(13)
    'SQL = SQL + "                '2938','2939','2940','2941','2942','2943','2944','2945','2946','2947','2948','2949'," + Chr(13) ' --> 07 OUTRAS FE
    'SQL = SQL + "                '3128','3551','3552','3553','3554','3555','3556','3930','3949'" + Chr(13) ' --> 07 OUTRAS EX
    SQL = SQL + "                 '1128','1253','1406','1407','1505','1506','1551','1552','1553'," + Chr(13) '
    SQL = SQL + "                 '1554','1555','1556','1557','1601','1602','1603','1604','1605'," + Chr(13) '
    SQL = SQL + "                 '1663','1664','1901','1902','1903','1905','1906','1907','1908'," + Chr(13) '
    SQL = SQL + "                 '1909','1911','1912','1913','1914','1915','1916','1917','1918'," + Chr(13) '
    SQL = SQL + "                 '1919','1920','1921','1922','1923','1924','1925','1926','1933'," + Chr(13) '
    SQL = SQL + "                 '1934','1935','1936','1937','1938','1939','1940','1941','1942'," + Chr(13) '
    SQL = SQL + "                 '1943','1944','1945','1946','1947','1948','1949','2128','2253'," + Chr(13) '
    SQL = SQL + "                 '2406','2407','2505','2506','2551','2552','2553','2554','2555'," + Chr(13) '
    SQL = SQL + "                 '2556','2557','2603','2663','2664','2901','2902','2903','2905'," + Chr(13) '
    SQL = SQL + "                 '2906','2907','2908','2909','2911','2912','2913','2914','2915'," + Chr(13) '
    SQL = SQL + "                 '2916','2917','2918','2919','2920','2921','2922','2923','2924'," + Chr(13) '
    SQL = SQL + "                 '2925','2933','2934','2935','2936','2937','2938','2939','2940'," + Chr(13) '
    SQL = SQL + "                 '2941','2942','2943','2944','2945','2946','2947','2948','2949'," + Chr(13) '
    SQL = SQL + "                 '3128','3551','3552','3553','3554','3555','3556','3930','3931'," + Chr(13) '
    SQL = SQL + "                 '3932','3933','3934','3935','3936','3937','3938','3939','3940'," + Chr(13) '
    SQL = SQL + "                 '3941','3942','3943','3944','3945','3946','3947','3948','3949' " + Chr(13) '
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("02-PARCELA IPI QUE NÃO INTEGRE BASE DE CALCULO ICMS") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM((ImpostoIpi) ),0)AS Entrada," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(0) AS Saida" + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + "                '1101','1102','1126','1401','1403','1501','1651','1653'," + Chr(13) ' --> 01 COMPRAS NE
    'SQL = SQL + "                '2101','2102','2103','2104','2105','2106','2107','2108','2109','2110','2111','2112'," + Chr(13)
    'SQL = SQL + "                '2113','2114','2115','2116','2117','2118','2119','2120','2121','2122','2123','2124'," + Chr(13)
    'SQL = SQL + "                '2125','2126','2401','2403','2501','2651','2653'," + Chr(13) ' --> 01 COMPRAS FE
    'SQL = SQL + "                '3101','3102','3103','3104','3105','3106','3107','3108','3109','3110','3111','3112'," + Chr(13)
    'SQL = SQL + "                '3113','3114','3115','3116','3117','3118','3119','3120','3121','3122','3123','3124'," + Chr(13)
    'SQL = SQL + "                '3125','3126','3127','3651','3652','3653'," + Chr(13) ' --> 01 COMPRAS EX
    'SQL = SQL + "                '1151','1152','1154','1408','1409','1451','1452','1658','1659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS NE
    'SQL = SQL + "                '2151','2152','2153','2154','2408','2409','2658','2659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS FE
    'SQL = SQL + "                '1201','1202','1209','1410','1411','1503','1504','1660','1662'," + Chr(13) ' --> 03 DEVOLUÇÕES NE
    'SQL = SQL + "                '2201','2202','2203','2204','2205','2206','2207','2208','2209'," + Chr(13)
    'SQL = SQL + "                '2410','2411','2503','2504','2660','2661','2662'," + Chr(13) ' --> 03 DEVOLUÇÕES FE
    'SQL = SQL + "                '3201','3202','3203','3204','3205','3206','3207','3208','3209','3410','3411','3503'," + Chr(13) ' --> 03 DEVOLUÇÕES EX
    'SQL = SQL + "                '1251','1252','1253','1254','1255','1256','1257'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA NE
    'SQL = SQL + "                '2251','2252','2253','2254','2255','2256','2257'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA FE
    'SQL = SQL + "                '3251'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA FE
    'SQL = SQL + "                '1301','1302','1303','1304','1305','1306'," + Chr(13) ' --> 05 COMUNICAÇÕES NE
    'SQL = SQL + "                '2301','2302','2303','2304','2305','2306'," + Chr(13) ' --> 05 COMUNICAÇÕES FE
    'SQL = SQL + "                '3301'," + Chr(13) ' --> 05 COMUNICAÇÕES EX
    'SQL = SQL + "                '1351','1352','1353','1354','1355','1356','1357','1358','1359','1360','1931','1932'," + Chr(13) ' --> 06 TRANSPORTES NE
    'SQL = SQL + "                '2351','2352','2353','2354','2355','2356','2931','2932'," + Chr(13) ' --> 06 TRANSPORTES FE
    'SQL = SQL + "                '3351','3352','3353','3354','3355','3356'," + Chr(13) ' --> 06 TRANSPORTES EX
    'SQL = SQL + "                '1128','1406','1407','1414','1415','1505','1506','1551','1552','1553','1554','1555'," + Chr(13)
    'SQL = SQL + "                '1556','1557','1601','1602','1603','1604','1605','1663','1664','1901','1902','1903'," + Chr(13)
    'SQL = SQL + "                '1904','1905','1906','1907','1908','1909','1910','1911','1912','1913','1914','1915'," + Chr(13)
    'SQL = SQL + "                '1916','1917','1918','1919','1920','1921','1922','1923','1924','1925','1926','1933'," + Chr(13)
    'SQL = SQL + "                '1934','1935','1936','1937','1938','1939','1940','1941','1942','1943','1944','1945'," + Chr(13)
    'SQL = SQL + "                '1946','1947','1948','1949'," + Chr(13) ' --> 07 OUTRAS NE
    'SQL = SQL + "                '2128','2406','2407','2414','2415','2505','2506','2551','2552','2553','2554','2555'," + Chr(13)
    'SQL = SQL + "                '2556','2557','2603','2663','2664','2901','2902','2903','2904','2905','2906','2907'," + Chr(13)
    'SQL = SQL + "                '2908','2909','2910','2911','2912','2913','2914','2915','2916','2917','2918','2919'," + Chr(13)
    'SQL = SQL + "                '2920','2921','2922','2923','2924','2925','2926','2933','2934','2935','2936','2937'," + Chr(13)
    'SQL = SQL + "                '2938','2939','2940','2941','2942','2943','2944','2945','2946','2947','2948','2949'," + Chr(13) ' --> 07 OUTRAS FE
    'SQL = SQL + "                '3128','3551','3552','3553','3554','3555','3556','3930','3949'" + Chr(13) ' --> 07 OUTRAS EX
    SQL = SQL + "                 '1128','1253','1406','1407','1505','1506','1551','1552','1553'," + Chr(13) '
    SQL = SQL + "                 '1554','1555','1556','1557','1601','1602','1603','1604','1605'," + Chr(13) '
    SQL = SQL + "                 '1663','1664','1901','1902','1903','1905','1906','1907','1908'," + Chr(13) '
    SQL = SQL + "                 '1909','1911','1912','1913','1914','1915','1916','1917','1918'," + Chr(13) '
    SQL = SQL + "                 '1919','1920','1921','1922','1923','1924','1925','1926','1933'," + Chr(13) '
    SQL = SQL + "                 '1934','1935','1936','1937','1938','1939','1940','1941','1942'," + Chr(13) '
    SQL = SQL + "                 '1943','1944','1945','1946','1947','1948','1949','2128','2253'," + Chr(13) '
    SQL = SQL + "                 '2406','2407','2505','2506','2551','2552','2553','2554','2555'," + Chr(13) '
    SQL = SQL + "                 '2556','2557','2603','2663','2664','2901','2902','2903','2905'," + Chr(13) '
    SQL = SQL + "                 '2906','2907','2908','2909','2911','2912','2913','2914','2915'," + Chr(13) '
    SQL = SQL + "                 '2916','2917','2918','2919','2920','2921','2922','2923','2924'," + Chr(13) '
    SQL = SQL + "                 '2925','2933','2934','2935','2936','2937','2938','2939','2940'," + Chr(13) '
    SQL = SQL + "                 '2941','2942','2943','2944','2945','2946','2947','2948','2949'," + Chr(13) '
    SQL = SQL + "                 '3128','3551','3552','3553','3554','3555','3556','3930','3931'," + Chr(13) '
    SQL = SQL + "                 '3932','3933','3934','3935','3936','3937','3938','3939','3940'," + Chr(13) '
    SQL = SQL + "                 '3941','3942','3943','3944','3945','3946','3947','3948','3949' " + Chr(13) '
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("03-ENERGIA ELETRICA/COMUNICAÇÃO") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(ValorContabil),0)AS Entrada," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(0) AS Saida" + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + "                '1251','1252','1253','1254','1255','1256','1257'," + Chr(13) ' -->  ENERGIA ELÉTRICA NE
    'SQL = SQL + "                '2251','2252','2253','2254','2255','2256','2257'," + Chr(13) ' -->  ENERGIA ELÉTRICA FE
    'SQL = SQL + "                '3251'," + Chr(13) ' -->  ENERGIA ELÉTRICA EX
    'SQL = SQL + "                '1301','1302','1303','1304','1305','1306'," + Chr(13) ' -->  COMUNICAÇÕES NE
    'SQL = SQL + "                '2301','2302','2303','2304','2305','2306'," + Chr(13) ' -->  COMUNICAÇÕES FE
    'SQL = SQL + "                '3301'" + Chr(13) ' -->  COMUNICAÇÕES EX
    SQL = SQL + "                '1253','2253'" + Chr(13) ' -->  ENERGIA ELÉTRICA
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("04-TRANSPORTE(PARCELA NÃO UTILIZADA)") + " ," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    'SQL = SQL + " SUM(0) AS Saida" + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '1351','1352','1353','1354','1355','1356','1357','1358','1359','1360','1931','1932'," + Chr(13) ' -->  TRANSPORTES NE
    SQL = SQL + "                '2351','2352','2353','2354','2355','2356','2931','2932'," + Chr(13) ' -->  TRANSPORTES FE
    SQL = SQL + "                '3351','3352','3353','3354','3355','3356'" + Chr(13) ' -->  TRANSPORTES EX
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("05-SUBCONTRATAÇÃO SERVIÇOS DE TRANSPORTES") + " ," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    'SQL = SQL + " SUM(0) AS Saida" + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '1351','1352','1353','1354','1355','1356','1357','1358','1359','1360','1931','1932'," + Chr(13) ' -->  TRANSPORTES NE
    SQL = SQL + "                '2351','2352','2353','2354','2355','2356','2931','2932'," + Chr(13) ' -->  TRANSPORTES FE
    SQL = SQL + "                '3351','3352','3353','3354','3355','3356'" + Chr(13) ' -->  TRANSPORTES EX
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("06-TRANSPORTES INICIADOS EM OUTROS PAISES/UF/TRANSPORTE MUNICIPAL") + " ," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    'SQL = SQL + " SUM(0) AS Saida" + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '1351','1352','1353','1354','1355','1356','1357','1358','1359','1360','1931','1932'," + Chr(13) ' -->  TRANSPORTES NE
    SQL = SQL + "                '2351','2352','2353','2354','2355','2356','2931','2932'," + Chr(13) ' -->  TRANSPORTES FE
    SQL = SQL + "                '3351','3352','3353','3354','3355','3356'" + Chr(13) ' -->  TRANSPORTES EX
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("07-ENTREGA FUTURA(SIMPLES FATURAMENTO") + " ," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(ValorContabil) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(NVL(ValorContabil,0)),0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '1922'," + Chr(13)
    SQL = SQL + "                '2922'" + Chr(13)
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("08-ATIVO IMOBILIZADO") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(ValorContabil),0)AS Entrada," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(0) AS Saida" + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '1551','2551','3551','1406','2406','1553','2553','3553'" + Chr(13)
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("09-MATERIAL DE USO E CONSUMO") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(ValorContabil),0)AS Entrada," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(0) AS Saida" + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '1556','2556','3556','1407','2407','1557','2557'" + Chr(13)
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("10-MERCADORIA COM SUSPENSÃO DO ICMS") + " ," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    'SQL = SQL + " SUM(0) AS Saida" + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '1999'" + Chr(13)
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("11-SIMPLES REMESSA(REM.POR CONTA DE ORDEM DE TERCEIRO") + " ," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '1999'" + Chr(13)
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("12-REMESSA/RETORNO DE ARMAZENAGEM/DEPÓSITO") + " ," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(ValorContabil) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(ValorContabil),0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '1905','1906','1907','1934','2905','2906','2907','2934'" + Chr(13)
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("13-REMESSA/RETORNO DE CONSIGNAÇÃO") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(ValorContabil),0)AS Entrada," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(0) AS Saida" + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '1917','1918','2917','2918'" + Chr(13)
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("14-OUTRAS") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(ValorContabil),0)AS Entrada," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(0) AS Saida" + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivEntradaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEntrada " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '1128','1933','2128','2933','3128'" + Chr(13)
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Me.Caption = "Totalizando Vendas VAF Exclusões ..."
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("01-PARCELA ICMS RETIDA POR ST") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(IcmsSt),0)AS Saida" + Chr(13)
    SQL = SQL + " FROM LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + "                '5101','5102','5103','5104','5105','5106','5107','5108','5109','5110','5111','5112'," + Chr(13)
    'SQL = SQL + "                '5113','5114','5115','5116','5117','5118','5119','5120','5121','5122','5123','5124'," + Chr(13)
    'SQL = SQL + "                '5125','5401','5402','5403','5404','5405','5501','5502','5651','5652','5653','5654'," + Chr(13)
    'SQL = SQL + "                '5655','5656','5667'," + Chr(13) ' --> 01 VENDAS NE
    'SQL = SQL + "                '6101','6102','6103','6104','6105','6106','6107','6108','6109','6110','6111','6112'," + Chr(13)
    'SQL = SQL + "                '6113','6114','6115','6116','6117','6118','6119','6120','6121','6122','6123','6124'," + Chr(13)
    'SQL = SQL + "                '6125','6401','6402','6403','6404','6501','6502','6651','6652','6653','6654','6655'," + Chr(13)
    'SQL = SQL + "                '6656','6667'," + Chr(13) ' --> 01 VENDAS FE
    'SQL = SQL + "                '7101','7102','7103','7104','7105','7106','7107','7108','7109','7110','7111','7112'," + Chr(13)
    'SQL = SQL + "                '7113','7114','7115','7116','7117','7118','7119','7120','7121','7122','7123','7124'," + Chr(13)
    'SQL = SQL + "                '7125','7126','7127','7501','7651','7654','7667'," + Chr(13) ' --> 01 VENDAS EX
    'SQL = SQL + "                '5151','5152','5153','5154','5155','5156','5408','5409','5451','5658','5659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS NE
    'SQL = SQL + "                '6151','6152','6153','6154','6155','6156','6408','6409','6658','6659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS FE
    'SQL = SQL + "                '5201','5202','5203','5204','5205','5206','5207','5208','5209','5410','5411','5503'," + Chr(13)
    'SQL = SQL + "                '5660','5661','5662'," + Chr(13) ' --> 03 DEVOLUÇÕES NE
    'SQL = SQL + "                '6201','6202','6203','6204','6205','6206','6207','6208','6209','6410','6411','6503'," + Chr(13)
    'SQL = SQL + "                '6660','6661','6662'," + Chr(13) ' --> 03 DEVOLUÇÕES FE
    'SQL = SQL + "                '7201','7202','7203','7204','7205','7206','7207','7211'," + Chr(13) ' --> 03 DEVOLUÇÕES EX
    'SQL = SQL + "                '5251','5252','5253','5254','5255','5256','5257','5258'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA NE
    'SQL = SQL + "                '6251','6252','6253','6254','6255','6256','6257','6258'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA FE
    'SQL = SQL + "                '7251'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA EX
    'SQL = SQL + "                '5301','5302','5303','5304','5305','5306','5307'," + Chr(13) ' --> 05 COMUNICAÇÕES NE
    'SQL = SQL + "                '6301','6302','6303','6304','6305','6306','6307'," + Chr(13) ' --> 05 COMUNICAÇÕES FE
    'SQL = SQL + "                '7301'," + Chr(13) ' --> 05 COMUNICAÇÕES EX
    'SQL = SQL + "                '5351','5352','5353','5354','5355','5356','5357','5358','5359','5360','5931','5932'," + Chr(13) ' --> 06 TRANSPORTES NE
    'SQL = SQL + "                '6351','6352','6353','6354','6355','6356','6357','6358','6359','6360','6931','6932'," + Chr(13) ' --> 06 TRANSPORTES FE
    'SQL = SQL + "                '7358'," + Chr(13) ' --> 06 TRANSPORTES EX
    'SQL = SQL + "                '5210','5412','5413','5414','5415','5504','5505','5551','5552','5553','5554','5555'," + Chr(13)
    'SQL = SQL + "                '5556','5557','5601','5602','5603','5604','5605','5606','5657','5663','5664','5665'," + Chr(13)
    'SQL = SQL + "                '5666','5901','5902','5903','5904','5905','5906','5907','5908','5909','5910','5911'," + Chr(13)
    'SQL = SQL + "                '5912','5913','5914','5915','5916','5917','5918','5919','5920','5921','5922','5923'," + Chr(13)
    'SQL = SQL + "                '5924','5925','5926','5927','5928','5929','5933','5934','5935','5936','5937','5938'," + Chr(13)
    'SQL = SQL + "                '5939','5940','5941','5942','5943','5944','5945','5946','5947','5948','5949'," + Chr(13) ' --> 07 OUTRAS NE
    'SQL = SQL + "                '6210','6412','6413','6414','6415','6504','6551','6552','6553','6554','6555','6556'," + Chr(13)
    'SQL = SQL + "                '6557','6603','6657','6663','6664','6665','6666','6901','6902','6903','6904','6905'," + Chr(13)
    'SQL = SQL + "                '6906','6907','6908','6909','6910','6911','6912','6913','6914','6915','6916','6917'," + Chr(13)
    'SQL = SQL + "                '6918','6919','6920','6921','6922','6923','6924','6925','6926','6927','6928','6929'," + Chr(13)
    'SQL = SQL + "                '6933','6934','6935','6936','6937','6938','6939','6940','6941','6942','6943','6944'," + Chr(13)
    'SQL = SQL + "                '6945','6946','6947','6948','6949'," + Chr(13) ' --> 07 OUTRAS FE
    'SQL = SQL + "                '7210','7551','7553','7554','7555','7556','7930','7949'" + Chr(13) ' --> 07 OUTRAS EX
    SQL = SQL + "                 '5412','5413','5504','5505','5551','5552','5553','5554','5555'," + Chr(13)
    SQL = SQL + "                 '5556','5557','5601','5602','5603','5604','5605','5606','5663',"
    SQL = SQL + "                 '5664','5665','5666','5901','5902','5903','5905','5906','5907',"
    SQL = SQL + "                 '5908','5909','5911','5912','5913','5914','5915','5916','5917',"
    SQL = SQL + "                 '5918','5919','5920','5921','5922','5923','5924','5925','5926',"
    SQL = SQL + "                 '5929','5930','5931','5932','5933','5934','5935','5936','5937',"
    SQL = SQL + "                 '5938','5939','5940','5941','5942','5943','5944','5945','5946',"
    SQL = SQL + "                 '5947','5948','5949','6412','6413','6504','6505','6551','6552',"
    SQL = SQL + "                 '6553','6554','6555','6556','6557','6603','6663','6664','6665',"
    SQL = SQL + "                 '6666','6667','6901','6902','6903','6905','6906','6907','6908',"
    SQL = SQL + "                 '6909','6911','6912','6913','6914','6915','6916','6917','6918',"
    SQL = SQL + "                 '6919','6920','6921','6922','6923','6924','6925','6926','6927',"
    SQL = SQL + "                 '6928','6929','6930','6931','6932','6933','6934','6935','6936',"
    SQL = SQL + "                 '6937','6938','6939','6940','6941','6942','6943','6944','6945',"
    SQL = SQL + "                 '6946','6947','6948','6949','7551','7552','7553','7554','7555',"
    SQL = SQL + "                 '7556','7930','7931','7932','7933','7934','7935','7936','7937',"
    SQL = SQL + "                 '7938','7939','7940','7941','7942','7943','7944','7945','7946',"
    SQL = SQL + "                 '7947','7948','7949'"
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("02-PARCELA IPI QUE NÃO INTEGRE BASE DE CALCULO ICMS") + " ," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM((ImpostoIpi) ),0)AS Saida" + Chr(13)
    SQL = SQL + " FROM LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + "                '5101','5102','5103','5104','5105','5106','5107','5108','5109','5110','5111','5112'," + Chr(13)
    'SQL = SQL + "                '5113','5114','5115','5116','5117','5118','5119','5120','5121','5122','5123','5124'," + Chr(13)
    'SQL = SQL + "                '5125','5401','5402','5403','5404','5405','5501','5502','5651','5652','5653','5654'," + Chr(13)
    'SQL = SQL + "                '5655','5656','5667'," + Chr(13) ' --> 01 VENDAS NE
    'SQL = SQL + "                '6101','6102','6103','6104','6105','6106','6107','6108','6109','6110','6111','6112'," + Chr(13)
    'SQL = SQL + "                '6113','6114','6115','6116','6117','6118','6119','6120','6121','6122','6123','6124'," + Chr(13)
    'SQL = SQL + "                '6125','6401','6402','6403','6404','6501','6502','6651','6652','6653','6654','6655'," + Chr(13)
    'SQL = SQL + "                '6656','6667'," + Chr(13) ' --> 01 VENDAS FE
    'SQL = SQL + "                '7101','7102','7103','7104','7105','7106','7107','7108','7109','7110','7111','7112'," + Chr(13)
    'SQL = SQL + "                '7113','7114','7115','7116','7117','7118','7119','7120','7121','7122','7123','7124'," + Chr(13)
    'SQL = SQL + "                '7125','7126','7127','7501','7651','7654','7667'," + Chr(13) ' --> 01 VENDAS EX
    'SQL = SQL + "                '5151','5152','5153','5154','5155','5156','5408','5409','5451','5658','5659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS NE
    'SQL = SQL + "                '6151','6152','6153','6154','6155','6156','6408','6409','6658','6659'," + Chr(13) ' --> 02 TRANSFERÊNCIAS FE
    'SQL = SQL + "                '5201','5202','5203','5204','5205','5206','5207','5208','5209','5410','5411','5503'," + Chr(13)
    'SQL = SQL + "                '5660','5661','5662'," + Chr(13) ' --> 03 DEVOLUÇÕES NE
    'SQL = SQL + "                '6201','6202','6203','6204','6205','6206','6207','6208','6209','6410','6411','6503'," + Chr(13)
    'SQL = SQL + "                '6660','6661','6662'," + Chr(13) ' --> 03 DEVOLUÇÕES FE
    'SQL = SQL + "                '7201','7202','7203','7204','7205','7206','7207','7211'," + Chr(13) ' --> 03 DEVOLUÇÕES EX
    'SQL = SQL + "                '5251','5252','5253','5254','5255','5256','5257','5258'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA NE
    'SQL = SQL + "                '6251','6252','6253','6254','6255','6256','6257','6258'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA FE
    'SQL = SQL + "                '7251'," + Chr(13) ' --> 04 ENERGIA ELÉTRICA EX
    'SQL = SQL + "                '5301','5302','5303','5304','5305','5306','5307'," + Chr(13) ' --> 05 COMUNICAÇÕES NE
    'SQL = SQL + "                '6301','6302','6303','6304','6305','6306','6307'," + Chr(13) ' --> 05 COMUNICAÇÕES FE
    'SQL = SQL + "                '7301'," + Chr(13) ' --> 05 COMUNICAÇÕES EX
    'SQL = SQL + "                '5351','5352','5353','5354','5355','5356','5357','5358','5359','5360','5931','5932'," + Chr(13) ' --> 06 TRANSPORTES NE
    'SQL = SQL + "                '6351','6352','6353','6354','6355','6356','6357','6358','6359','6360','6931','6932'," + Chr(13) ' --> 06 TRANSPORTES FE
    'SQL = SQL + "                '7358'," + Chr(13) ' --> 06 TRANSPORTES EX
    'SQL = SQL + "                '5210','5412','5413','5414','5415','5504','5505','5551','5552','5553','5554','5555'," + Chr(13)
    'SQL = SQL + "                '5556','5557','5601','5602','5603','5604','5605','5606','5657','5663','5664','5665'," + Chr(13)
    'SQL = SQL + "                '5666','5901','5902','5903','5904','5905','5906','5907','5908','5909','5910','5911'," + Chr(13)
    'SQL = SQL + "                '5912','5913','5914','5915','5916','5917','5918','5919','5920','5921','5922','5923'," + Chr(13)
    'SQL = SQL + "                '5924','5925','5926','5927','5928','5929','5933','5934','5935','5936','5937','5938'," + Chr(13)
    'SQL = SQL + "                '5939','5940','5941','5942','5943','5944','5945','5946','5947','5948','5949'," + Chr(13) ' --> 07 OUTRAS NE
    'SQL = SQL + "                '6210','6412','6413','6414','6415','6504','6551','6552','6553','6554','6555','6556'," + Chr(13)
    'SQL = SQL + "                '6557','6603','6657','6663','6664','6665','6666','6901','6902','6903','6904','6905'," + Chr(13)
    'SQL = SQL + "                '6906','6907','6908','6909','6910','6911','6912','6913','6914','6915','6916','6917'," + Chr(13)
    'SQL = SQL + "                '6918','6919','6920','6921','6922','6923','6924','6925','6926','6927','6928','6929'," + Chr(13)
    'SQL = SQL + "                '6933','6934','6935','6936','6937','6938','6939','6940','6941','6942','6943','6944'," + Chr(13)
    'SQL = SQL + "                '6945','6946','6947','6948','6949'," + Chr(13) ' --> 07 OUTRAS FE
    'SQL = SQL + "                '7210','7551','7553','7554','7555','7556','7930','7949'" + Chr(13) ' --> 07 OUTRAS EX
    SQL = SQL + "                 '5412','5413','5504','5505','5551','5552','5553','5554','5555'," + Chr(13)
    SQL = SQL + "                 '5556','5557','5601','5602','5603','5604','5605','5606','5663',"
    SQL = SQL + "                 '5664','5665','5666','5901','5902','5903','5905','5906','5907',"
    SQL = SQL + "                 '5908','5909','5911','5912','5913','5914','5915','5916','5917',"
    SQL = SQL + "                 '5918','5919','5920','5921','5922','5923','5924','5925','5926',"
    SQL = SQL + "                 '5929','5930','5931','5932','5933','5934','5935','5936','5937',"
    SQL = SQL + "                 '5938','5939','5940','5941','5942','5943','5944','5945','5946',"
    SQL = SQL + "                 '5947','5948','5949','6412','6413','6504','6505','6551','6552',"
    SQL = SQL + "                 '6553','6554','6555','6556','6557','6603','6663','6664','6665',"
    SQL = SQL + "                 '6666','6667','6901','6902','6903','6905','6906','6907','6908',"
    SQL = SQL + "                 '6909','6911','6912','6913','6914','6915','6916','6917','6918',"
    SQL = SQL + "                 '6919','6920','6921','6922','6923','6924','6925','6926','6927',"
    SQL = SQL + "                 '6928','6929','6930','6931','6932','6933','6934','6935','6936',"
    SQL = SQL + "                 '6937','6938','6939','6940','6941','6942','6943','6944','6945',"
    SQL = SQL + "                 '6946','6947','6948','6949','7551','7552','7553','7554','7555',"
    SQL = SQL + "                 '7556','7930','7931','7932','7933','7934','7935','7936','7937',"
    SQL = SQL + "                 '7938','7939','7940','7941','7942','7943','7944','7945','7946',"
    SQL = SQL + "                 '7947','7948','7949'"
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("03-ENERGIA ELETRICA/COMUNICAÇÃO") + " ," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    'SQL = SQL + " SUM(ValorContabil) AS Saida" + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '5251','5252','5253','5254','5255','5256','5257','5258'," + Chr(13) ' -->  ENERGIA ELÉTRICA NE
    SQL = SQL + "                '6251','6252','6253','6254','6255','6256','6257','6258'," + Chr(13) ' -->  ENERGIA ELÉTRICA FE
    SQL = SQL + "                '7251'," + Chr(13) ' --> ENERGIA ELÉTRICA EX
    SQL = SQL + "                '5301','5302','5303','5304','5305','5306','5307'," + Chr(13) ' -->  COMUNICAÇÕES NE
    SQL = SQL + "                '6301','6302','6303','6304','6305','6306','6307'," + Chr(13) ' -->  COMUNICAÇÕES FE
    SQL = SQL + "                '7301'" + Chr(13) ' -->  COMUNICAÇÕES EX
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("04-TRANSPORTE(PARCELA NÃO UTILIZADA)") + " ," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    'SQL = SQL + " SUM(0) AS Saida" + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '5351','5352','5353','5354','5355','5356','5357','5358','5359','5360','5931','5932'," + Chr(13) ' -->  TRANSPORTES NE
    SQL = SQL + "                '6351','6352','6353','6354','6355','6356','6357','6358','6359','6360','6931','6932'," + Chr(13) ' -->  TRANSPORTES FE
    SQL = SQL + "                '7358'" + Chr(13) ' -->  TRANSPORTES EX
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("05-SUBCONTRATAÇÃO SERVIÇOS DE TRANSPORTES") + " ," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    'SQL = SQL + " SUM(0) AS Saida" + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '5351','5352','5353','5354','5355','5356','5357','5358','5359','5360','5931','5932'," + Chr(13) ' -->  TRANSPORTES NE
    SQL = SQL + "                '6351','6352','6353','6354','6355','6356','6357','6358','6359','6360','6931','6932'," + Chr(13) ' -->  TRANSPORTES FE
    SQL = SQL + "                '7358'" + Chr(13) ' -->  TRANSPORTES EX
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("06-TRANSPORTES INICIADOS EM OUTROS PAISES/UF/TRANSPORTE MUNICIPAL") + " ," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    'SQL = SQL + " SUM(ValorContabil) AS Saida" + Chr(13)
    SQL = SQL + " NVL(SUM(ValorContabil),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '5932'," + Chr(13) ' -->  TRANSPORTES NE
    SQL = SQL + "                '6932'" + Chr(13) ' -->  TRANSPORTES FE
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("07-ENTREGA FUTURA(SIMPLES FATURAMENTO") + " ," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    'SQL = SQL + " SUM(ValorContabil) AS Saida" + Chr(13)
    SQL = SQL + " NVL(SUM(ValorContabil),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '5922'," + Chr(13)
    SQL = SQL + "                '6922'" + Chr(13)
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("08-ATIVO IMOBILIZADO") + " ," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    'SQL = SQL + " SUM(ValorContabil) AS Saida" + Chr(13)
    SQL = SQL + " NVL(SUM(ValorContabil),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '5412','5551','5552','5553','5554','5555'," + Chr(13)
    SQL = SQL + "                '6412','6551','6552','6553','6554','6555'," + Chr(13)
    SQL = SQL + "                '7551','7553'" + Chr(13)
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("09-MATERIAL DE USO E CONSUMO") + " ," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    'SQL = SQL + " SUM(ValorContabil) AS Saida" + Chr(13)
    SQL = SQL + " NVL(SUM(ValorContabil),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '5413','5556','5557','6413','6556','6557','7556'" + Chr(13)
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("10-MERCADORIA COM SUSPENSÃO DO ICMS") + " ," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    'SQL = SQL + " SUM(0) AS Saida" + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '5999'" + Chr(13) ' -->  TRANSPORTES NE
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("11-SIMPLES REMESSA(REM.POR CONTA DE ORDEM DE TERCEIRO") + " ," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    'SQL = SQL + " SUM(ValorContabil) AS Saida" + Chr(13)
    SQL = SQL + " NVL(SUM(ValorContabil),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '5555','5666','5923','6505','6666','6923'" + Chr(13)
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("12-REMESSA/RETORNO DE ARMAZENAGEM/DEPÓSITO") + " ," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    'SQL = SQL + " SUM(ValorContabil) AS Saida" + Chr(13)
    SQL = SQL + " NVL(SUM(ValorContabil),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '5906','5907','5934','6906','6907','6934'" + Chr(13)
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("13-REMESSA/RETORNO DE CONSIGNAÇÃO") + " ," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    'SQL = SQL + " SUM(ValorContabil) AS Saida" + Chr(13)
    SQL = SQL + " NVL(SUM(ValorContabil),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '5917','5918','6917','6918'" + Chr(13)
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
    '****************************************************************************************************************************
    SQL = " INSERT INTO " + "T" + UsuarioCodigo + "_LivDamefVafExRel" + Chr(13)
    SQL = SQL + " SELECT" + Chr(13)
    SQL = SQL + MSqlStr(TblWorkEmp("Empresa")) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMin) + " ," + Chr(13)
    SQL = SQL + MSqlDat(TxtDataMax) + " ," + Chr(13)
    SQL = SQL + MSqlStr("14-OUTRAS") + " ," + Chr(13)
'Alterado em 29/05/2012 por: Junior
    'SQL = SQL + " SUM(0) AS Entrada," + Chr(13)
    SQL = SQL + " NVL(SUM(0),0) AS Entrada," + Chr(13)
    'SQL = SQL + " SUM(ValorContabil) AS Saida" + Chr(13)
    SQL = SQL + " NVL(SUM(ValorContabil),0) AS Saida" + Chr(13)
    SQL = SQL + " FROM LivSaidaApu" + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   DataEmissao " + MSqlDatBt(TxtDataMin, TxtDataMax) + Chr(13)
    SQL = SQL + " AND   Cfop IN (" + Chr(13)
    SQL = SQL + "                '5949','6949','7949'" + Chr(13)
    SQL = SQL + "               )" + Chr(13)
    AbreTabela.SqlSELECT (SQL): Termometro.Value = Termometro.Value + 1
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
