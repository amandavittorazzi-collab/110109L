VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "VBUProgress.ocx"
Begin VB.Form FrmVarPdvEcf 
   Caption         =   "Importação PDV para o Sistema de Vendas Ecf"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11475
   BeginProperty Font 
      Name            =   "Arial"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmVarPdvEcf.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin Threed.SSFrame FraImprimir 
      Height          =   6375
      Left            =   30
      TabIndex        =   0
      Top             =   -30
      Width           =   11415
      _Version        =   65536
      _ExtentX        =   20135
      _ExtentY        =   11245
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
      Begin VB.TextBox TxtArqCam 
         Height          =   315
         Left            =   400
         TabIndex        =   7
         Top             =   3315
         Width           =   6400
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Cancelar"
         Height          =   800
         Left            =   6100
         Picture         =   "FrmVarPdvEcf.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   5300
         Width           =   4500
      End
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&OK"
         Height          =   800
         Left            =   700
         Picture         =   "FrmVarPdvEcf.frx":0894
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   5300
         Width           =   4500
      End
      Begin Threed.SSFrame FraCod 
         Height          =   1485
         Left            =   400
         TabIndex        =   1
         Top             =   250
         Width           =   6400
         _Version        =   65536
         _ExtentX        =   11289
         _ExtentY        =   2619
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
         Begin Threed.SSOption OptMarca 
            Height          =   195
            Index           =   1
            Left            =   2400
            TabIndex        =   4
            Top             =   850
            Width           =   1845
            _Version        =   65536
            _ExtentX        =   3263
            _ExtentY        =   344
            _StockProps     =   78
            Caption         =   "GZ Sistemas"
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
         Begin Threed.SSOption OptMarca 
            Height          =   195
            Index           =   2
            Left            =   4300
            TabIndex        =   5
            Top             =   850
            Width           =   1845
            _Version        =   65536
            _ExtentX        =   3263
            _ExtentY        =   344
            _StockProps     =   78
            Caption         =   "Simus - e_conect"
            ForeColor       =   8388736
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin Threed.SSOption OptMarca 
            Height          =   195
            Index           =   0
            Left            =   300
            TabIndex        =   3
            Top             =   850
            Width           =   1850
            _Version        =   65536
            _ExtentX        =   3263
            _ExtentY        =   344
            _StockProps     =   78
            Caption         =   "Simus - BR 500"
            ForeColor       =   255
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.Label Label1 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "Este programa gera os arquivos do PDV para o Sistema de Vendas Ecf"
            Height          =   210
            Left            =   200
            TabIndex        =   2
            Top             =   300
            Width           =   6000
         End
      End
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   255
         Left            =   400
         Top             =   4410
         Visible         =   0   'False
         Width           =   6400
         _ExtentX        =   11298
         _ExtentY        =   450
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
         Picture         =   "FrmVarPdvEcf.frx":0E1E
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
      Begin VBUProgressBarControl.VBUProgress Termometro2 
         Height          =   255
         Left            =   8970
         Top             =   4770
         Visible         =   0   'False
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   450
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
         Picture         =   "FrmVarPdvEcf.frx":0E3A
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
      Begin VBUProgressBarControl.VBUProgress Termometro1 
         Height          =   255
         Left            =   7410
         Top             =   4770
         Visible         =   0   'False
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   450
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
         Picture         =   "FrmVarPdvEcf.frx":0E56
         FillStyle       =   1
         Value           =   50
         CaptionStyle    =   1
      End
      Begin VB.Label LblLinha 
         Alignment       =   2  'Center
         BackColor       =   &H80000018&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   400
         TabIndex        =   11
         Top             =   4800
         Visible         =   0   'False
         Width           =   6400
      End
      Begin VB.Label LblNome 
         Alignment       =   2  'Center
         BackColor       =   &H80000018&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   7400
         TabIndex        =   10
         Top             =   4500
         Visible         =   0   'False
         Width           =   3100
      End
      Begin VB.Label LblArqProd 
         AutoSize        =   -1  'True
         Caption         =   "Caminho dos  Arquivos de Pdv :"
         Height          =   210
         Left            =   400
         TabIndex        =   6
         Top             =   3120
         Width           =   2625
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   3180
         Left            =   7400
         Picture         =   "FrmVarPdvEcf.frx":0E72
         Stretch         =   -1  'True
         Top             =   1100
         Width           =   3030
      End
   End
End
Attribute VB_Name = "FrmVarPdvEcf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim A
Dim AA
'*********************************************************************************************************************************
Dim Wz As String
Dim MsLista As String
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    Me.Show
    TxtArqCam = UCase("F:\")
    On Error GoTo 1000
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    Open Arq For Input As #1
    Line Input #1, WW
    TxtArqCam = UCase(WW)
    Line Input #1, WW
    OptMarca(0).Value = True
1000
    Close 1
End Sub
Private Sub OptMarca_Click(Index As Integer, Value As Integer)
    If Index = 1 Then
        LblArqProd.Visible = True
        TxtArqCam.Visible = True
    Else
        LblArqProd.Visible = False
        TxtArqCam.Visible = False
    End If
End Sub
Private Sub TxtArqCam_GotFocus()
    TxtArqCam.SelStart = 0
    TxtArqCam.SelLength = Len(TxtArqCam)
    TxtArqCam.BackColor = &H80000016
End Sub
Private Sub TxtArqCam_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = vbKeyUp Then SendKeys "+{TAB}"
    If KeyCode = vbKeyDown Then SendKeys "{TAB}"
End Sub
Private Sub TxtArqCam_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii = 8 Then Exit Sub
    If KeyAscii = 13 Then KeyAscii = 0: SendKeys "{TAB}": Exit Sub
End Sub
Private Sub TxtArqCam_LostFocus()
    TxtArqCam.BackColor = &H80000005
    If Right(TxtArqCam, 1) <> "\" And OptMarca(0) = False Then TxtArqCam.SetFocus
    Arq = CaminhoRelatorio + Mid(Me.Name, 4) + ".Txt"
    Open Arq For Output As #1
    Print #1, TxtArqCam
    Close 1
End Sub
Private Sub CmdImpOK_Click()
    MsLista = ""
    If OptMarca(0).Value = True Then ImportarBr500: Unload Me: Exit Sub
    If OptMarca(1).Value = True Then ImportarGz: Unload Me: Exit Sub
    If OptMarca(2).Value = True Then ImportarEConect: Unload Me: Exit Sub
End Sub
Private Sub ImportarGz()
    Arq = TxtArqCam + "MOVOUTRA.TXT"
    '****************************************************************************************************************************
    If Not (ArquivExiste(Arq)) Then
        MsgBox "Não Existe o Arquivo : " + Arq, vbCritical, "Atenção  ! ! !"
        Exit Sub
    End If
    '****************************************************************************************************************************
    Loja = TblWorkEmp("Empresa")
    DataBase = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM VendaEcf WHERE Empresa = " + MSqlStr(Loja) + " AND Data = " + MSqlDat(DataBase)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Set TblCons = Nothing
        Screen.MousePointer = 0
        Me.Hide: Msg = MsgBox("Já existe Fechamento para esta empresa nesta data, Continuar ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção!"): Me.Show: DoEvents
        If Msg = vbNo Then Exit Sub
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = FileLen(Arq)
    Termometro.Visible = True
    LblNome.Visible = True
    LblLinha.Visible = True
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    CmdImpCancel.Enabled = False
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + Usuariooracle + "." + "VendaOut" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + Usuariooracle + "." + "VendaOutX" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + Usuariooracle + "." + "VendaOut" + Chr(13)
    SQL = SQL + "(Linha      VARCHAR(6)," + Chr(13)
    SQL = SQL + " Codigo     VARCHAR(7)," + Chr(13)
    SQL = SQL + " Ecf        VARCHAR2(2)," + Chr(13)
    SQL = SQL + " Depto      VARCHAR(2)," + Chr(13)
    SQL = SQL + " Quantidade Number(10,3)," + Chr(13)
    SQL = SQL + " Total      Number(16,4))" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + Usuariooracle + "." + "VendaOutX" + Chr(13)
    SQL = SQL + "(Ecf                      VARCHAR(2)," + Chr(13)
    SQL = SQL + " Inicial                  VARCHAR(6)," + Chr(13)
    SQL = SQL + " Final                    VARCHAR(6)," + Chr(13)
    SQL = SQL + " Total                    Number(16,4)," + Chr(13)
    SQL = SQL + " Cancelado                Number(16,4)," + Chr(13)
    SQL = SQL + " Totalizador02            Number(16,4)," + Chr(13)                                         ' 2,16%
    SQL = SQL + " Totalizador03            Number(16,4)," + Chr(13)                                         ' 3,10%
    SQL = SQL + " Totalizador07            Number(16,4)," + Chr(13)
    SQL = SQL + " Totalizador12            Number(16,4)," + Chr(13)
    SQL = SQL + " Totalizador18            Number(16,4)," + Chr(13)
    SQL = SQL + " Totalizador25            Number(16,4)," + Chr(13)
    SQL = SQL + " TotalizadorIsentas       Number(16,4)," + Chr(13)
    SQL = SQL + " TotalizadorOutras        Number(16,4)," + Chr(13)
    SQL = SQL + " TotalizadorSubstituicao  Number(16,4)," + Chr(13)
    SQL = SQL + " TotalizadorNaoTributados Number(16,4)," + Chr(13)
    SQL = SQL + " TotalizadorDescontos     Number(16,4)," + Chr(13)
    SQL = SQL + " TotalizadorCancelamentos Number(16,4)," + Chr(13)
    SQL = SQL + " TotalizadorAcrescimos    Number(16,4))" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Linha = 0
    '****************************************************************************************************************************
    Dim Inicial(99) As String
    Dim Final(99) As String
    Dim Totalizador(99) As Double
    Dim Cancelado(99) As Double
    Dim Totalizador02(99)  As Double                                                               ' 2,16%
    Dim Totalizador03(99)  As Double                                                               ' 3,10%
    Dim Totalizador07(99)  As Double
    Dim Totalizador12(99)  As Double
    Dim Totalizador18(99)  As Double
    Dim Totalizador25(99)  As Double
    Dim TotalizadorIsentas(99)  As Double
    Dim TotalizadorOutras(99)  As Double
    Dim TotalizadorSubstituicao(99)  As Double
    Dim TotalizadorNaoTributados(99) As Double
    Dim TotalizadorDescontos(99)  As Double
    Dim TotalizadorCancelamentos(99)  As Double
    Dim TotalizadorAcrescimos(99)  As Double
    '****************************************************************************************************************************
    For A = 1 To 99
        Inicial(A) = "999999"
        Final(A) = "000000"
        Totalizador(A) = 0
        Cancelado(A) = 0
        Totalizador02(A) = 0                                                                       ' 2,16%
        Totalizador03(A) = 0                                                                       ' 3,10%
        Totalizador07(A) = 0
        Totalizador12(A) = 0
        Totalizador18(A) = 0
        Totalizador25(A) = 0
        TotalizadorIsentas(A) = 0
        TotalizadorOutras(A) = 0
        TotalizadorSubstituicao(A) = 0
        TotalizadorNaoTributados(A) = 0
        TotalizadorDescontos(A) = 0
        TotalizadorCancelamentos(A) = 0
        TotalizadorAcrescimos(A) = 0
    Next A
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    Open Arq For Input As #1
    While Not (EOF(1))
        Line Input #1, Wz
        Linha = Linha + 1
       'If Not (Mid(Wz, 16, 2) = "01" And Mid(Wz, 393, 6) <> "000000" And MFormat(Mid(Wz, 466, 2), "##") = "13") Then GoTo Proximo    ' PARA TESTE
        If Mid(Wz, 111, 2) + Mid(Wz, 109, 2) + Mid(Wz, 107, 2) = Format(TblWorkEmp("Data"), "DDMMYY") Then
            If (Mid(Wz, 494, 1) <> " " And (Mid(Wz, 16, 2) = "01" Or Mid(Wz, 16, 2) = "10" Or Mid(Wz, 16, 2) = "04")) Or (Val(Mid(Wz, 496, 4)) = Val(Mid(Wz, 33, 4)) And (Mid(Wz, 16, 2) = "01" Or Mid(Wz, 16, 2) = "10" Or Mid(Wz, 16, 2) = "04")) Or (Val(Mid(Wz, 495, 5)) = Val(Mid(Wz, 33, 5)) And (Mid(Wz, 16, 2) = "01" Or Mid(Wz, 16, 2) = "10" Or Mid(Wz, 16, 2) = "04")) Then
                '****************************************************************************************************************
                LblLinha.Caption = Trim(MFormat(Linha, "######") + " " + Left(Wz, 100))
                DoEvents
                Termometro.Value = Termometro.Value + Len(Wz)
                '****************************************************************************************************************
                '********************************* VENDA ************************************************************************
                '****************************************************************************************************************
                If Mid(Wz, 16, 2) = "01" Then
                    If Mid(Wz, 393, 6) <> "000000" Then
                        Ecf = MFormat(Mid(Wz, 466, 2), "##")
                    Else
                        Ecf = MFormat(Mid(Wz, 466, 2) + 50, "##")
                    End If
                    Cupom = Mid(Wz, 1, 6)
                    '************************************************************************************************************
                    If Mid(Wz, 487, 1) = "2" And Val(Mid(Wz, 492, 7)) = Val(Mid(Wz, 59, 12)) Then
                        Barra = "00000002" + MFormat(Mid(Wz, 488, 4), "####") + "0"                                                   ' VARIAVEL
                    Else
                        If Val(Mid(Wz, 496, 4)) = Val(Mid(Wz, 33, 4)) Then
                            Barra = "00000002" + MFormat(Mid(Wz, 496, 4), "####") + "0"                                               ' VARIAVEL
                        Else
                            Barra = Mid(Wz, 487, 13)
                        End If
                    End If
                    Barra = MFormat(Barra, "{#############}")
                    Redutor = Mid(Barra, 8, 5) + "-" + Right(Barra, 1)
                    '************************************************************************************************************
                    '************************************************************************************************************
                    '************************************************************************************************************
                    SQL = "SELECT Codigo,Departamento FROM CadProduto WHERE Ean = " + MSqlStr(Barra) + " OR Ean13 = " + MSqlStr(Barra)
                    Set TblCons = AbreTabela.SqlSELECT(SQL)
                    If TblCons.EOF Then
                        Set TblCons = Nothing
                        SQL = "SELECT Codigo,Departamento FROM CadProduto WHERE Codigo = " + MSqlStr(Redutor)
                        Set TblCons = AbreTabela.SqlSELECT(SQL)
                    End If
                    If TblCons.EOF Then
                        Codigo = "00000-0"
                        Depto = "00"
                    Else
                        Codigo = TblCons("Codigo")
                        Depto = TblCons("Departamento")
                    End If
                    Set TblCons = Nothing
                    '************************************************************************************************************
                    Quantidade = Mid(Wz, 39, 8) / 1000
                    Total = MVal(Mid(Wz, 59, 12)) / 100 - MVal(Mid(Wz, 512, 11)) / 100  '  (VALOR - ABATIMENTO)
                    '************************************************************************************************************
                    Trib = Mid(Wz, 367, 1)
                    Aliq = Mid(Wz, 368, 2)
                    '************************************************************************************************************
                    If Cupom < Inicial(Ecf) Then Inicial(Ecf) = Cupom
                    If Cupom > Final(Ecf) Then Final(Ecf) = Cupom
                    '************************************************************************************************************
                    Totalizador(Ecf) = Totalizador(Ecf) + Total
                    If Trib = "T" And Aliq = "07" Then Totalizador07(Ecf) = Totalizador07(Ecf) + Total
                    If Trib = "T" And Aliq = "12" Then Totalizador12(Ecf) = Totalizador12(Ecf) + Total
                    If Trib = "T" And Aliq = "18" Then Totalizador18(Ecf) = Totalizador18(Ecf) + Total
                    If Trib = "T" And Aliq = "25" Then Totalizador25(Ecf) = Totalizador25(Ecf) + Total
                    If Trib = "I" Then TotalizadorIsentas(Ecf) = TotalizadorIsentas(Ecf) + Total
                    If Trib = "G" Then TotalizadorOutras(Ecf) = TotalizadorOutras(Ecf) + Total
                    If Trib = "F" Then TotalizadorSubstituicao(Ecf) = TotalizadorSubstituicao(Ecf) + Total
                    '************************************************************************************************************
                    SQL = "INSERT INTO " + Usuariooracle + "." + "VendaOut (" + Chr(13)
                    SQL = SQL + " Linha," + Chr(13)
                    SQL = SQL + " Codigo," + Chr(13)
                    SQL = SQL + " Ecf," + Chr(13)
                    SQL = SQL + " Depto," + Chr(13)
                    SQL = SQL + " Quantidade," + Chr(13)
                    SQL = SQL + " Total)" + Chr(13)
                    SQL = SQL + " VALUES (   " + Chr(13)
                    SQL = SQL + MSqlStr(MFormat(Linha, "######")) + "," + Chr(13)
                    SQL = SQL + MSqlStr(Codigo) + "," + Chr(13)
                    SQL = SQL + MSqlStr(Ecf) + "," + Chr(13)
                    SQL = SQL + MSqlStr(Depto) + "," + Chr(13)
                    SQL = SQL + MSqlNum(Quantidade) + "," + Chr(13)
                    SQL = SQL + MSqlNum(Total) + ")" + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '****************************************************************************************************************
                    '********************************* ARREDONDAMENTO ***************************************************************
                    '****************************************************************************************************************
                    TotalizadorDescontos(Ecf) = TotalizadorDescontos(Ecf) + MVal(Mid(Wz, 523, 1)) / 1000
                    '****************************************************************************************************************
                End If
            End If
            '****************************************************************************************************************
            '********************************* DESCONTO *********************************************************************
            '****************************************************************************************************************
            If Mid(Wz, 16, 2) = "02" Then
               Total = Mid(Wz, 59, 12) / 100
               If Mid(Wz, 15, 1) = "T" Then
                   Ecf = MFormat(Mid(Wz, 466, 2), "##")
               Else
                   Ecf = MFormat(Mid(Wz, 466, 2) + 50, "##")
               End If
               Trib = Mid(Wz, 367, 1)
               If Trib = "F" Then TotalizadorDescontos(Ecf) = TotalizadorDescontos(Ecf) + Total
            End If
            '****************************************************************************************************************
            '********************************* ACRESCIMO ********************************************************************
            '****************************************************************************************************************
            If Mid(Wz, 16, 2) = "05" Then
               Total = Mid(Wz, 59, 12) / 100
               If Mid(Wz, 15, 1) = "T" Then
                   Ecf = MFormat(Mid(Wz, 99, 2), "##")
               Else
                   Ecf = MFormat(Mid(Wz, 99, 2) + 50, "##")
               End If
               Trib = Mid(Wz, 367, 1)
               If Trib = "F" Then TotalizadorAcrescimos(Ecf) = TotalizadorAcrescimos(Ecf) + Total
            End If
            '****************************************************************************************************************
            '********************************* CANCELADO ********************************************************************
            '****************************************************************************************************************
            If Mid(Wz, 16, 2) = "04" Then
            End If
            '****************************************************************************************************************
            LblNome = Trim(Codigo + "-" + Barra)
            DoEvents
            '****************************************************************************************************************
        End If
Proximo:
    Wend
    Close
    '****************************************************************************************************************************
    LblNome = "Aguarde..."
    DoEvents
    '****************************************************************************************************************************
    For A = 1 To 99
        If Totalizador(A) > 0 Then
            SQL = "INSERT INTO " + Usuariooracle + "." + "VendaOutX (" + Chr(13)
            SQL = SQL + " Ecf," + Chr(13)
            SQL = SQL + " Inicial," + Chr(13)
            SQL = SQL + " Final," + Chr(13)
            SQL = SQL + " Total," + Chr(13)
            SQL = SQL + " Cancelado," + Chr(13)
            SQL = SQL + " Totalizador02," + Chr(13)
            SQL = SQL + " Totalizador03," + Chr(13)
            SQL = SQL + " Totalizador07," + Chr(13)
            SQL = SQL + " Totalizador12," + Chr(13)
            SQL = SQL + " Totalizador18," + Chr(13)
            SQL = SQL + " Totalizador25," + Chr(13)
            SQL = SQL + " TotalizadorIsentas," + Chr(13)
            SQL = SQL + " TotalizadorOutras," + Chr(13)
            SQL = SQL + " TotalizadorSubstituicao," + Chr(13)
            SQL = SQL + " TotalizadorNaoTributados," + Chr(13)
            SQL = SQL + " TotalizadorDescontos," + Chr(13)
            SQL = SQL + " TotalizadorCancelamentos," + Chr(13)
            SQL = SQL + " TotalizadorAcrescimos)" + Chr(13)
            SQL = SQL + " VALUES (   " + Chr(13)
            SQL = SQL + MSqlStr(MFormat(A, "##")) + "," + Chr(13)
            SQL = SQL + MSqlStr(Inicial(A)) + "," + Chr(13)
            SQL = SQL + MSqlStr(Final(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(Totalizador(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(Cancelado(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(Totalizador02(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(Totalizador03(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(Totalizador07(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(Totalizador12(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(Totalizador18(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(Totalizador25(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(TotalizadorIsentas(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(TotalizadorOutras(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(TotalizadorSubstituicao(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(TotalizadorNaoTributados(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(TotalizadorDescontos(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(TotalizadorCancelamentos(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(TotalizadorAcrescimos(A)) + ")" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        End If
    Next A
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    '****************************************************************************************************************************
    Termometro.Visible = False
    LblNome.Visible = False
    LblLinha.Visible = False
    '****************************************************************************************************************************
    LblNome = ""
    LblLinha = ""
    '****************************************************************************************************************************
    ImportarOut
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Me.Hide
    MsgBox "REGISTROS GERADOS:" + Chr(13) + Chr(13) + MsLista, vbExclamation, "Atenção  ! ! !"
    '****************************************************************************************************************************
    Unload Me
End Sub
Private Sub ImportarOut()
    '****************************************************************************************************************************
    Dim TotValor(20) As Double
    Dim ProValor(20) As String
    Dim UF As String
    Dim MsListaLin As String
    '****************************************************************************************************************************
    SQL = "SELECT Cep.Uf AS Uf" + Chr(13)
    SQL = SQL + " FROM CadEmpresa,Cep" + Chr(13)
    SQL = SQL + " WHERE CadEmpresa.Cep=Cep.Codigo" + Chr(13)
    SQL = SQL + " AND CadEmpresa.Codigo=" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    UF = TblCons("Uf")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    MsListaLin = " "
    '****************************************************************************************************************************
    Call SqlLdrExist
    '****************************************************************************************************************************
    LblLinha.Visible = True
    LblLinha = Titulo + "     Importando Registro"
    LblNome.Visible = True
    LblNome.Caption = "ANALISANDO VENDAS ECF"
    DoEvents
    '****************************************************************************************************************************
    Call SqlLdrCtl(CaminhoOracle, "VendaEcf", "C:\LINNER\ControlVendaEcf.Txt", 1, False)
    Call SqlLdrCtl(CaminhoOracle, "VendaEcfProd", "C:\LINNER\ControlVendaEcfProd.Txt", 2, False)
    Call SqlLdrCtl(CaminhoOracle, "VendaEcfItem", "C:\LINNER\ControlVendaEcfItem.Txt", 3, False)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    LblLinha = Titulo + "     Importando Registro"
    LblNome.Caption = "SELECIONADO REGISTROS"
    DoEvents
    '****************************************************************************************************************************
    Termometro1.Value = 0
    Termometro2.Value = 0
    '****************************************************************************************************************************
    Termometro1.Visible = True
    Termometro2.Visible = True
    '****************************************************************************************************************************
    SQL = "SELECT Max(Registro) AS Registro FROM VendaEcf"
    SQL = SQL + " WHERE Empresa = " + AspTip + TblWorkEmp("Empresa") + AspTip
    Set TblVendaEcf = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblVendaEcf("Registro")) Then
        Registro = TblWorkEmp("Empresa") + "000000"
    Else
        Registro = CStr(Val(TblVendaEcf("Registro")))
    End If
    '****************************************************************************************************************************
    SQL = "SELECT Ecf,Codigo,"
    SQL = SQL + " SUM(Quantidade) AS Quantidade,"
    SQL = SQL + " SUM(Total) AS Total"
    SQL = SQL + " FROM " + Usuariooracle + "." + "VendaOut"
    SQL = SQL + " GROUP BY Ecf,Codigo"
    SQL = SQL + " ORDER BY Ecf,Codigo"
    Set TblConsOut = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblConsOut.EOF) Then
        Ecf = ""
        TblConsOut.MoveFirst
        While Not (TblConsOut.EOF)
            Termometro2.Value = Termometro2.Value + 1
            '********************************************************************************************************************
            If Ecf <> TblConsOut("Ecf") Then
                Ecf = TblConsOut("Ecf")
                '****************************************************************************************************************
                Registro = Registro + 1
                '****************************************************************************************************************
                GoSub GeraHead
                LblNome = "Importando Registro : " + MFormat(Registro, "########") + "     Empresa : " + Empresa + "     Ecf  : " + Ecf
                GoSub GeraItem
                DoEvents
                Termometro1.Value = Termometro1.Value + 1
                '****************************************************************************************************************
                SQL = "SELECT Count(*) FROM ("
                SQL = SQL + " SELECT Ecf,Codigo,"
                SQL = SQL + " SUM(Quantidade) AS Quantidade,"
                SQL = SQL + " SUM(Total) AS Total"
                SQL = SQL + " FROM " + Usuariooracle + "." + "VendaOut"
                SQL = SQL + " WHERE "
                SQL = SQL + " Codigo <> " + MSqlStr("00000-0")
                SQL = SQL + " AND "
                SQL = SQL + " Ecf = " + MSqlStr(Ecf)
                SQL = SQL + " GROUP BY Ecf,Codigo"
                SQL = SQL + " ORDER BY Ecf,Codigo"
                SQL = SQL + " )"
                Set TblConsCount = AbreTabela.SqlSELECT(SQL)
                Termometro2.Value = 0
                Termometro2.Max = TblConsCount(0)
                Set TblConsCount = Nothing
                '****************************************************************************************************************
                LblLinha = "Importando Registro : " + MFormat(Registro, "########") + "     Empresa : " + Empresa + "     Ecf  : " + Ecf + "     Ajustando Cancelamentos e Descontos"
                '****************************************************************************************************************
            End If
            '********************************************************************************************************************
            Produto = TblConsOut("Codigo")
            Quantidade = TblConsOut("Quantidade")
            If Quantidade = 0 Then Quantidade = 1
            Custo = TblConsOut("Total")
            Unitario = MVal(Custo) / MVal(Quantidade)
            Total = TblConsOut("Total")
            '********************************************************************************************************************
            GoSub GeraProduto
            '********************************************************************************************************************
            LblLinha = "Importando Registro : " + MFormat(Registro, "########") + "     Empresa : " + Empresa + "     Ecf  : " + Ecf + "     Produto  : " + Produto
            '********************************************************************************************************************
            TblConsOut.MoveNext
        Wend
    End If
    Set TblConsOut = Nothing
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Termometro1.Visible = False
    Termometro2.Visible = False
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    Close #1
    Close #2
    Close #3
    '****************************************************************************************************************************
    LblLinha = "Aguarde !!! " + "Exportando Heard ..."
    LblNome = "Aguarde ...": DoEvents
    '****************************************************************************************************************************
    Call SqlLdrExe("C:\LINNER\ControlVendaEcf.Txt")
    '****************************************************************************************************************************
    LblLinha = "Aguarde !!! " + "Exportando Produtos  ..."
    LblNome = "Aguarde ...": DoEvents
    '****************************************************************************************************************************
    Call SqlLdrExe("C:\LINNER\ControlVendaEcfProd.Txt")
    '****************************************************************************************************************************
    LblLinha = "Aguarde !!! " + "Exportando Produtos Resumo Fiscal ..."
    LblNome = "Aguarde ...": DoEvents
    '****************************************************************************************************************************
    Call SqlLdrExe("C:\LINNER\ControlVendaEcfItem.Txt")
    '****************************************************************************************************************************
    SQL = "SELECT Registro,Ecf FROM VendaEcf WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + "AND  Data = " + MSqlDat(TblWorkEmp("Data"))
    Set TblVendaEcf = AbreTabela.SqlSELECT(SQL)
    If Not (TblVendaEcf.EOF) Then
        TblVendaEcf.MoveFirst
        While Not (TblVendaEcf.EOF)
            Ecf = TblVendaEcf("Ecf")
            Registro = TblVendaEcf("Registro")
            '********************************************************************************************************************
            SQL = "SELECT * FROM  " + Usuariooracle + ".VendaOutX"
            SQL = SQL + " WHERE Ecf = " + AspTip + Ecf + AspTip
            Set TblVendaOutX = AbreTabela.SqlSELECT(SQL)
            If Not (TblVendaOutX.EOF) Then
               '*****************************************************************************************************************
               If TblVendaOutX("Totalizador02") > 0 And (TblVendaOutX("TotalizadorDescontos") + TblVendaOutX("TotalizadorAcrescimos")) > 0 Then
                    SQL = " UPDATE VendaOutX SET " + Chr(13)
                    SQL = SQL + " Totalizador02 =  ROUND(Totalizador02 - (TotalizadorDescontos + TotalizadorAcrescimos),2)" + Chr(13)
                    SQL = SQL + " WHERE Ecf = " + AspTip + Ecf + AspTip + Chr(13)
                    SQL = SQL + " AND   (TotalizadorDescontos + TotalizadorAcrescimos) > 0"
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    SQL = " UPDATE VendaOutX SET " + Chr(13)
                    SQL = SQL + " TotalizadorDescontos =  0 ," + Chr(13)
                    SQL = SQL + " TotalizadorAcrescimos =  0 " + Chr(13)
                    SQL = SQL + " WHERE Ecf = " + AspTip + Ecf + AspTip + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
               End If
               '*****************************************************************************************************************
               If TblVendaOutX("Totalizador03") > 0 And (TblVendaOutX("TotalizadorDescontos") + TblVendaOutX("TotalizadorAcrescimos")) > 0 Then
                    SQL = " UPDATE VendaOutX SET " + Chr(13)
                    SQL = SQL + " Totalizador03 =  ROUND(Totalizador03 - (TotalizadorDescontos + TotalizadorAcrescimos),2)" + Chr(13)
                    SQL = SQL + " WHERE Ecf = " + AspTip + Ecf + AspTip + Chr(13)
                    SQL = SQL + " AND   (TotalizadorDescontos + TotalizadorAcrescimos) > 0"
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    SQL = " UPDATE VendaOutX SET " + Chr(13)
                    SQL = SQL + " TotalizadorDescontos =  0 ," + Chr(13)
                    SQL = SQL + " TotalizadorAcrescimos =  0 " + Chr(13)
                    SQL = SQL + " WHERE Ecf = " + AspTip + Ecf + AspTip + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
               End If
              '*****************************************************************************************************************
               If TblVendaOutX("Totalizador07") > 0 And (TblVendaOutX("TotalizadorDescontos") + TblVendaOutX("TotalizadorAcrescimos")) > 0 Then
                    SQL = " UPDATE VendaOutX SET " + Chr(13)
                    SQL = SQL + " Totalizador07 =  ROUND(Totalizador07 - (TotalizadorDescontos + TotalizadorAcrescimos),2)" + Chr(13)
                    SQL = SQL + " WHERE Ecf = " + AspTip + Ecf + AspTip + Chr(13)
                    SQL = SQL + " AND   (TotalizadorDescontos + TotalizadorAcrescimos) > 0"
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    SQL = " UPDATE VendaOutX SET " + Chr(13)
                    SQL = SQL + " TotalizadorDescontos =  0 ," + Chr(13)
                    SQL = SQL + " TotalizadorAcrescimos =  0 " + Chr(13)
                    SQL = SQL + " WHERE Ecf = " + AspTip + Ecf + AspTip + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
               End If
                '*****************************************************************************************************************
               If TblVendaOutX("Totalizador12") > 0 And (TblVendaOutX("TotalizadorDescontos") + TblVendaOutX("TotalizadorAcrescimos")) > 0 Then
                    SQL = " UPDATE VendaOutX SET " + Chr(13)
                    SQL = SQL + " Totalizador12 =  ROUND(Totalizador12 - (TotalizadorDescontos + TotalizadorAcrescimos),2)" + Chr(13)
                    SQL = SQL + " WHERE Ecf = " + AspTip + Ecf + AspTip + Chr(13)
                    SQL = SQL + " AND   (TotalizadorDescontos + TotalizadorAcrescimos) > 0"
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    SQL = " UPDATE VendaOutX SET " + Chr(13)
                    SQL = SQL + " TotalizadorDescontos =  0 ," + Chr(13)
                    SQL = SQL + " TotalizadorAcrescimos =  0 " + Chr(13)
                    SQL = SQL + " WHERE Ecf = " + AspTip + Ecf + AspTip + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
               End If
               '*****************************************************************************************************************
               If TblVendaOutX("Totalizador18") > 0 And (TblVendaOutX("TotalizadorDescontos") + TblVendaOutX("TotalizadorAcrescimos")) > 0 Then
                    SQL = " UPDATE VendaOutX SET " + Chr(13)
                    SQL = SQL + " Totalizador18 =  ROUND(Totalizador18 - (TotalizadorDescontos + TotalizadorAcrescimos),2)" + Chr(13)
                    SQL = SQL + " WHERE Ecf = " + AspTip + Ecf + AspTip + Chr(13)
                    SQL = SQL + " AND   (TotalizadorDescontos + TotalizadorAcrescimos) > 0"
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    SQL = " UPDATE VendaOutX SET " + Chr(13)
                    SQL = SQL + " TotalizadorDescontos =  0 ," + Chr(13)
                    SQL = SQL + " TotalizadorAcrescimos =  0 " + Chr(13)
                    SQL = SQL + " WHERE Ecf = " + AspTip + Ecf + AspTip + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
               End If
               '*****************************************************************************************************************
               If TblVendaOutX("Totalizador25") > 0 And (TblVendaOutX("TotalizadorDescontos") + TblVendaOutX("TotalizadorAcrescimos")) > 0 Then
                    SQL = " UPDATE VendaOutX SET " + Chr(13)
                    SQL = SQL + " Totalizador25 =  ROUND(Totalizador25 - (TotalizadorDescontos + TotalizadorAcrescimos),2)" + Chr(13)
                    SQL = SQL + " WHERE Ecf = " + AspTip + Ecf + AspTip + Chr(13)
                    SQL = SQL + " AND   (TotalizadorDescontos + TotalizadorAcrescimos) > 0"
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    SQL = " UPDATE VendaOutX SET " + Chr(13)
                    SQL = SQL + " TotalizadorDescontos =  0 ," + Chr(13)
                    SQL = SQL + " TotalizadorAcrescimos =  0 " + Chr(13)
                    SQL = SQL + " WHERE Ecf = " + AspTip + Ecf + AspTip + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
               End If
               '*****************************************************************************************************************
               If TblVendaOutX("TotalizadorIsentas") > 0 And (TblVendaOutX("TotalizadorDescontos") + TblVendaOutX("TotalizadorAcrescimos")) > 0 Then
                    SQL = " UPDATE VendaOutX SET " + Chr(13)
                    SQL = SQL + " TotalizadorIsentas =  ROUND(TotalizadorIsentas - (TotalizadorDescontos + TotalizadorAcrescimos),2)" + Chr(13)
                    SQL = SQL + " WHERE Ecf = " + AspTip + Ecf + AspTip + Chr(13)
                    SQL = SQL + " AND   (TotalizadorDescontos + TotalizadorAcrescimos) > 0"
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    SQL = " UPDATE VendaOutX SET " + Chr(13)
                    SQL = SQL + " TotalizadorDescontos =  0 ," + Chr(13)
                    SQL = SQL + " TotalizadorAcrescimos =  0 " + Chr(13)
                    SQL = SQL + " WHERE Ecf = " + AspTip + Ecf + AspTip + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
               End If
               '*****************************************************************************************************************
               If TblVendaOutX("TotalizadorOutras") > 0 And (TblVendaOutX("TotalizadorDescontos") + TblVendaOutX("TotalizadorAcrescimos")) > 0 Then
                    SQL = " UPDATE VendaOutX SET " + Chr(13)
                    SQL = SQL + " TotalizadorOutras =  ROUND(TotalizadorOutras - (TotalizadorDescontos + TotalizadorAcrescimos),2)" + Chr(13)
                    SQL = SQL + " WHERE Ecf = " + AspTip + Ecf + AspTip + Chr(13)
                    SQL = SQL + " AND   (TotalizadorDescontos + TotalizadorAcrescimos) > 0"
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    SQL = " UPDATE VendaOutX SET " + Chr(13)
                    SQL = SQL + " TotalizadorDescontos =  0 ," + Chr(13)
                    SQL = SQL + " TotalizadorAcrescimos =  0 " + Chr(13)
                    SQL = SQL + " WHERE Ecf = " + AspTip + Ecf + AspTip + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
               End If
               '*****************************************************************************************************************
               If TblVendaOutX("TotalizadorSubstituicao") > 0 And (TblVendaOutX("TotalizadorDescontos") + TblVendaOutX("TotalizadorAcrescimos")) > 0 Then
                    SQL = " UPDATE VendaOutX SET " + Chr(13)
                    SQL = SQL + " TotalizadorSubstituicao =  ROUND(TotalizadorSubstituicao - (TotalizadorDescontos + TotalizadorAcrescimos),2)" + Chr(13)
                    SQL = SQL + " WHERE Ecf = " + AspTip + Ecf + AspTip + Chr(13)
                    SQL = SQL + " AND   (TotalizadorDescontos + TotalizadorAcrescimos) > 0"
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    SQL = " UPDATE VendaOutX SET " + Chr(13)
                    SQL = SQL + " TotalizadorDescontos =  0 ," + Chr(13)
                    SQL = SQL + " TotalizadorAcrescimos =  0 " + Chr(13)
                    SQL = SQL + " WHERE Ecf = " + AspTip + Ecf + AspTip + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
               End If
               '*****************************************************************************************************************
               If TblVendaOutX("TotalizadorNaoTributados") > 0 And (TblVendaOutX("TotalizadorDescontos") + TblVendaOutX("TotalizadorAcrescimos")) > 0 Then
                    SQL = " UPDATE VendaOutX SET " + Chr(13)
                    SQL = SQL + " TotalizadorNaoTributados =  ROUND(TotalizadorNaoTributados - (TotalizadorDescontos + TotalizadorAcrescimos),2)" + Chr(13)
                    SQL = SQL + " WHERE Ecf = " + AspTip + Ecf + AspTip + Chr(13)
                    SQL = SQL + " AND   (TotalizadorDescontos + TotalizadorAcrescimos) > 0"
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
                    SQL = " UPDATE VendaOutX SET " + Chr(13)
                    SQL = SQL + " TotalizadorDescontos =  0 ," + Chr(13)
                    SQL = SQL + " TotalizadorAcrescimos =  0 " + Chr(13)
                    SQL = SQL + " WHERE Ecf = " + AspTip + Ecf + AspTip + Chr(13)
                    AbreTabela.SqlSELECT (SQL)
                    '************************************************************************************************************
               End If
            End If
            '********************************************************************************************************************
            SQL = " UPDATE VendaOutX SET " + Chr(13)
            SQL = SQL + " Total =  Totalizador02 + Totalizador03 + Totalizador07 + Totalizador12 + Totalizador18 + Totalizador25 + TotalizadorIsentas +TotalizadorOutras+ TotalizadorSubstituicao + TotalizadorNaoTributados - TotalizadorDescontos + TotalizadorAcrescimos" + Chr(13)
            SQL = SQL + " WHERE Ecf = " + AspTip + Ecf + AspTip
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "SELECT * FROM  " + Usuariooracle + ".VendaOutX"
            SQL = SQL + " WHERE Ecf = " + AspTip + Ecf + AspTip
            Set TblVendaOutX = AbreTabela.SqlSELECT(SQL)
            If Not (TblVendaOutX.EOF) Then
                Tot02 = TblVendaOutX("Totalizador02")    ' 2,16%
                Tot03 = TblVendaOutX("Totalizador03")    ' 3,10%
                Tot07 = TblVendaOutX("Totalizador07")
                Tot12 = TblVendaOutX("Totalizador12")
                Tot18 = TblVendaOutX("Totalizador18")
                Tot25 = TblVendaOutX("Totalizador25")
                TotIsentas = TblVendaOutX("TotalizadorIsentas")
                TotOutras = TblVendaOutX("TotalizadorOutras")
                TotSubstituicao = TblVendaOutX("TotalizadorSubstituicao")
                TotNaoTributados = TblVendaOutX("TotalizadorNaoTributados")
                TotDescontos = TblVendaOutX("TotalizadorDescontos")
                TotCancelamentos = TblVendaOutX("TotalizadorCancelamentos")
                TotAcrescimos = TblVendaOutX("TotalizadorAcrescimos")
                If Tot02 + Tot03 + Tot07 + Tot12 + Tot18 + Tot25 + TotIsentas + TotOutras + TotSubstituicao + TotNaoTributados > 0 Then
                    LeituraZ = True
                Else
                    LeituraZ = False
                End If
            Else
                LeituraZ = False
            End If
            Set TblVendaOutX = Nothing
            '********************************************************************************************************************
            If CaminhoCliente = "SAVEG" Then
                CodTot07 = "15827-5"              '  7%
                CodTot12 = "03041-4"              ' 12%
                CodTot18 = "03599-8"              ' 18%"
                CodTot25 = "03042-2"              ' 25%
                CodTotIsentas = "03598-0"         ' ISENTO
                CodTotSubstituicao = "02948-3"    ' ST
                CodTotNaoTributados = "03598-0"   ' NAO TRIB
            Else
                CodTot02 = "30006-3"              '  2,16%
                CodTot03 = "30007-1"              '  3,10%
                CodTot07 = "30002-0"              '  7%
                CodTot12 = "30003-9"              ' 12%
                CodTot18 = "30001-2"              ' 18%"
                CodTot25 = "30004-7"              ' 25%
                CodTotIsentas = "30000-4"         ' ISENTO
                CodTotSubstituicao = "30005-5"    ' ST
            End If
            '********************************************************************************************************************
            If LeituraZ = True Then
                SQL = "UPDATE VendaEcfItem  SET Desconto = Total - " + MSqlNum(Tot02) + ", Total =  " + MSqlNum(Tot02) + " WHERE Registro = " + MSqlStr(Registro) + " AND Produto = " + MSqlStr(CodTot02): AbreTabela.SqlSELECT (SQL)
                SQL = "UPDATE VendaEcfItem  SET Desconto = Total - " + MSqlNum(Tot03) + ", Total =  " + MSqlNum(Tot03) + " WHERE Registro = " + MSqlStr(Registro) + " AND Produto = " + MSqlStr(CodTot03): AbreTabela.SqlSELECT (SQL)
                SQL = "UPDATE VendaEcfItem  SET Desconto = Total - " + MSqlNum(Tot07) + ", Total =  " + MSqlNum(Tot07) + " WHERE Registro = " + MSqlStr(Registro) + " AND Produto = " + MSqlStr(CodTot07): AbreTabela.SqlSELECT (SQL)
                SQL = "UPDATE VendaEcfItem  SET Desconto = Total - " + MSqlNum(Tot12) + ", Total =  " + MSqlNum(Tot12) + " WHERE Registro = " + MSqlStr(Registro) + " AND Produto = " + MSqlStr(CodTot12): AbreTabela.SqlSELECT (SQL)
                SQL = "UPDATE VendaEcfItem  SET Desconto = Total - " + MSqlNum(Tot18) + ", Total =  " + MSqlNum(Tot18) + " WHERE Registro = " + MSqlStr(Registro) + " AND Produto = " + MSqlStr(CodTot18): AbreTabela.SqlSELECT (SQL)
                SQL = "UPDATE VendaEcfItem  SET Desconto = Total - " + MSqlNum(Tot25) + ", Total =  " + MSqlNum(Tot25) + " WHERE Registro = " + MSqlStr(Registro) + " AND Produto = " + MSqlStr(CodTot25): AbreTabela.SqlSELECT (SQL)
                SQL = "UPDATE VendaEcfItem  SET Desconto =  " + MSqlNum(0) + ", Total = Unitario WHERE Registro = " + MSqlStr(Registro) + " AND Produto = " + MSqlStr(CodTotIsentas): AbreTabela.SqlSELECT (SQL)
                SQL = "UPDATE VendaEcfItem  SET Desconto =  " + MSqlNum(0) + ", Total = Unitario WHERE Registro = " + MSqlStr(Registro) + " AND Produto = " + MSqlStr(CodTotSubstituicao): AbreTabela.SqlSELECT (SQL)
            End If
            '********************************************************************************************************************
            SQL = "SELECT * FROM (" + Chr(13)
            SQL = SQL + "         SELECT ROWID " + Chr(13)
            SQL = SQL + "         FROM VendaEcfItem " + Chr(13)
            SQL = SQL + "         WHERE Registro = " + MSqlStr(Registro) + Chr(13)
            SQL = SQL + "         ORDER BY Total DESC" + Chr(13)
            SQL = SQL + "         )" + Chr(13)
            SQL = SQL + " WHERE ROWNUM = 1"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            '********************************************************************************************************************
            SQL = " UPDATE VendaEcfItem SET " + Chr(13)
            SQL = SQL + " Desconto = " + MSqlNum(TotDescontos) + "," + Chr(13)
            SQL = SQL + " Total =  Total - " + MSqlNum(TotDescontos) + Chr(13)
            SQL = SQL + " WHERE ROWID = " + MSqlStr(TblCons("ROWID"))
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            SQL = "UPDATE VendaEcf  SET Cancelado = " + MSqlNum(TotCancelamentos) + " WHERE Registro = " + MSqlStr(Registro): AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            TblVendaEcf.MoveNext
        Wend
    End If
    Set TblVendaEcf = Nothing
    MsLista = MsLista + MsListaLin + Chr(13)
    Exit Sub
    '****************************************************************************************************************************
GeraHead:
    '****************************************************************************************************************************
    '********************************************* HEAD *************************************************************************
    '****************************************************************************************************************************
    Data = TblWorkEmp("Data")
    Empresa = TblWorkEmp("Empresa")
    Associado = "0000"
    EstoqueOk = ""
    CANCELADOOK = ""
    BloqueioFinal = ""
    RegContabil = ""
    GemsOk = ""
    GerencialOk = ""
    '****************************************************************************************************************************
    Icms = 0
    IcmsSt = 0
    BaseIcms = 0
    BaseIcmsSt = 0
    ValorContabil = 0
    ValorTotal = 0
    Desconto = 0
    '****************************************************************************************************************************
    TipoMovimento = "001"
    '****************************************************************************************************************************
    Cfop = "5102"
    '****************************************************************************************************************************
    UsuarioCadastro = Usuariooracle
    Observacao = "GERADO BASE RESUMO ECF DO DIA"
    '****************************************************************************************************************************
    SQL = "SELECT * FROM  " + Usuariooracle + ".VendaOutX"
    SQL = SQL + " WHERE Ecf = " + AspTip + Ecf + AspTip
    Set TblVendaOutX = AbreTabela.SqlSELECT(SQL)
    Inicial = TblVendaOutX("Inicial")
    Final = TblVendaOutX("Final")
    Cancelado = TblVendaOutX("Cancelado")
    Set TblVendaOutX = Nothing
    '****************************************************************************************************************************
    If Ecf > 50 Then
        '************************************************************************************************************************
        Inicial = "000000"
        Final = "000000"
        '************************************************************************************************************************
        Cancelado = "0"
        BaseIcms = "0"
        Icms = "0"
        ValorContabil = "0"
        Desconto = "0"
        BaseIcmsSt = "0"
        IcmsSt = "0"
        ValorTotal = "0"
        '************************************************************************************************************************
        GerencialOk = "X"
        '************************************************************************************************************************
    End If
    '****************************************************************************************************************************
    SqlLdrBuf = 1
    For SqlLdrCol = 1 To SqlLdrNome(0, SqlLdrBuf)
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Registro") Then SqlLdrCpo = MFormat(Registro, "########"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Empresa") Then SqlLdrCpo = MFormat(Empresa, "##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Data") Then SqlLdrCpo = MFormat(Data, "##/##/####"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("TipoMovimento") Then SqlLdrCpo = MFormat(TipoMovimento, "###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Cfop") Then SqlLdrCpo = MFormat(Cfop, "####"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Ecf") Then SqlLdrCpo = MFormat(Ecf, "##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Desconto") Then SqlLdrCpo = MFormat(Desconto, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("ValorContabil") Then SqlLdrCpo = MFormat(ValorContabil, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("ValorTotal") Then SqlLdrCpo = MFormat(ValorTotal, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Observacao") Then SqlLdrCpo = Observacao: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Icms") Then SqlLdrCpo = MFormat(Icms, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("BaseIcms") Then SqlLdrCpo = MFormat(BaseIcms, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("EstoqueOk") Then SqlLdrCpo = EstoqueOk: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("CanceladoOk") Then SqlLdrCpo = CANCELADOOK: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("UsuarioCadastro") Then SqlLdrCpo = UsuarioCadastro: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("IcmsST") Then SqlLdrCpo = MFormat(IcmsSt, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("BaseIcmsST") Then SqlLdrCpo = MFormat(BaseIcmsSt, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("RegFiscal") Then SqlLdrCpo = RegFiscal: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("ConferidoOk") Then SqlLdrCpo = ConferidoOk: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Cancelado") Then SqlLdrCpo = MFormat(Cancelado, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Inicial") Then SqlLdrCpo = MFormat(Inicial, "######"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Final") Then SqlLdrCpo = MFormat(Final, "######"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("BloqueioFinal") Then SqlLdrCpo = BloqueioFinal: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("RegContabil") Then SqlLdrCpo = RegContabil: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("GemsOk") Then SqlLdrCpo = GemsOk: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("GerencialOk") Then SqlLdrCpo = GerencialOk: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Comissao") Then SqlLdrCpo = MFormat(0, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("ValorGlobal") Then SqlLdrCpo = MFormat(0, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Associado") Then SqlLdrCpo = MFormat(Associado, "####"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("GemsGerencialOk") Then SqlLdrCpo = "": Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("DescontoRateio") Then SqlLdrCpo = MFormat(0, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 1000
1000
    Next SqlLdrCol
    '****************************************************************************************************************************
    MsListaLin = MsListaLin + "ECF" + Ecf + " DIA:" + Left(CStr(Data), 2) + "  " + MFormat(Registro, "########")
    If Len(MsListaLin) > 40 Then
        MsLista = MsLista + MsListaLin + Chr(13)
        MsListaLin = " "
    Else
        MsListaLin = MsListaLin + " "
    End If
    '****************************************************************************************************************************
    Return
GeraProduto:
    '****************************************************************************************************************************
    '********************************************* PRODUTO 3 ********************************************************************
    '****************************************************************************************************************************
    If Quantidade = 0 Then Return
    '****************************************************************************************************************************
    SqlLdrBuf = 2
    For SqlLdrCol = 1 To SqlLdrNome(0, SqlLdrBuf)
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Registro") Then SqlLdrCpo = MFormat(Registro, "########"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 2000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Produto") Then SqlLdrCpo = Produto: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 2000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Quantidade") Then SqlLdrCpo = MFormat(Quantidade, "99999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 2000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Unitario") Then SqlLdrCpo = MFormat(Unitario, "9999999999#.####"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 2000
        If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Total") Then SqlLdrCpo = MFormat(Total, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 2000
        
2000
    Next SqlLdrCol
    '****************************************************************************************************************************
    Return
GeraItem:
    For A = 1 To 20
        TotValor(A) = 0
    Next A
    '****************************************************************************************************************************
    SQL = "SELECT Depto,"
    SQL = SQL + " SUM(Total) AS Total"
    SQL = SQL + " FROM " + Usuariooracle + "." + "VendaOut"
    SQL = SQL + " WHERE Ecf = " + AspTip + Ecf + AspTip
    SQL = SQL + " GROUP BY Depto"
    SQL = SQL + " ORDER BY Depto"
    Set TblConsOutDepto = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    If Not (TblConsOutDepto.EOF) Then
        TblConsOutDepto.MoveFirst
        While Not (TblConsOutDepto.EOF)
            DeptoCod = TblConsOutDepto("Depto")
            Total = TblConsOutDepto("Total")
            SQL = "SELECT Tributacao FROM CadProdutoDepartamento WHERE Codigo = " + AspTip + DeptoCod + AspTip
            Set TblConsDeptoTrib = AbreTabela.SqlSELECT(SQL)
            If TblConsDeptoTrib.EOF Then
                Tributacao = "5"
            Else
                Tributacao = TblConsDeptoTrib("Tributacao")
            End If
            Set TblConsDeptoTrib = Nothing
            If Tributacao = "0" Then Tributacao = "5"
            '********************************************************************************************************************
            If EmpresaTipo = "M" And Tributacao <= "4" Then
                If EmpresaAliquota = 2.16 Then
                    Tributacao = "8"
                Else
                    Tributacao = "9"
                End If
            End If
            '********************************************************************************************************************
            If Tributacao = "1" Then TotValor(1) = TotValor(1) + Total:    ProValor(1) = "30001-2"    ' 18%"
            If Tributacao = "2" Then TotValor(2) = TotValor(2) + Total:    ProValor(2) = "30002-0"    '  7%
            If Tributacao = "3" Then TotValor(3) = TotValor(3) + Total:    ProValor(3) = "30003-9"    ' 12%
            If Tributacao = "4" Then TotValor(4) = TotValor(4) + Total:    ProValor(4) = "30004-7"    ' 25%
            If Tributacao = "5" Then TotValor(11) = TotValor(11) + Total:  ProValor(11) = "30000-4"   ' NAO TRIB
            If Tributacao = "6" Then TotValor(11) = TotValor(11) + Total:  ProValor(11) = "30000-4"   ' ISENTO
            If Tributacao = "7" Then TotValor(13) = TotValor(13) + Total:  ProValor(13) = "30005-5"   ' ST
            If Tributacao = "8" Then TotValor(14) = TotValor(14) + Total:  ProValor(14) = "30006-3"   ' 2.16%
            If Tributacao = "9" Then TotValor(15) = TotValor(15) + Total:  ProValor(15) = "30007-1"   ' 3.10%
            TblConsOutDepto.MoveNext
        Wend
        Set TblConsOutDepto = Nothing
    End If
    For A = 1 To 20
        If TotValor(A) > 0 Then
            Total = TotValor(A)
            Produto = ProValor(A)
            '********************************************************************************************************************
            SQL = "SELECT Nome,Unidade, Situacao, CustoFinal , Ipi, Icm, Departamento,Decreto FROM CadProduto WHERE Codigo = " + AspTip + Produto + AspTip
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                Set TblCons = Nothing
                Return
            End If
            '********************************************************************************************************************
            Unidade = "un"
            STributaria = TblCons("Situacao")
            Departamento = TblCons("Departamento")
            Decreto = TblCons("Decreto")
            Situacao = TblCons("Situacao")
            Nome = TblCons("Nome")
            Set TblCons = Nothing
            '********************************************************************************************************************
            SQL = "SELECT * FROM LivSTributaria WHERE Codigo = " + AspTip + Situacao + AspTip
            Set TblConsLivSTributaria = AbreTabela.SqlSELECT(SQL)
            TipoSTrib = TblConsLivSTributaria("Tipo")
            If TipoSTrib <> "ST" Then
                Chave = Decreto + "-" + UF + "-" + Cfop
            Else
                If Right(Cfop, 3) = "152" Then
                    Chave = Decreto + "-" + UF + "-" + Left(Cfop, 1) + "409"
                Else
                    Chave = Decreto + "-" + UF + "-" + Left(Cfop, 1) + "411"
                End If
            End If
            '********************************************************************************************************************
            SQL = "SELECT * FROM LivDepartamento WHERE Chave = " + AspTip + Chave + AspTip
            Set TblConsDecreto = AbreTabela.SqlSELECT(SQL)
            If TblConsDecreto.EOF Then
                DoEvents
                Ms = Produto + " " + Nome + Chr(13) + Chr(13)
                Ms = Ms + "Não existe a CHAVE " + Chave + Chr(13) + Chr(13)
                Ms = Ms + " no Departamentos Fiscais/Decretos"
                MsgBox Ms, vbCritical, "Atenção ! ! !"
                DoEvents
                Icms = 0
                BasedeCalculoIcms = 0
                BasedeCalculoIpi = 0
                Reducao = 0
            Else
                Icms = TblConsDecreto("IcmsAliquota")
                BasedeCalculoIcms = TblConsDecreto("IcmsBase")
                Reducao = 100 - BasedeCalculoIcms
            End If
            '********************************************************************************************************************
            'NAO CALCULA REDUÇÃO
            '********************************************************************************************************************
            Reducao = 0
            Total = Int(Total * 100 + 0.5) / 100
            Unitario = Total
            Quantidade = 1
            PisBase = 0
            Pis = 0
            CofinsBase = 0
            Cofins = 0
            CofinsBase = 0
            '********************************************************************************************************************
            BaseIcmsSt = 0
            ValorIcmsSt = 0
            '********************************************************************************************************************
            Set TblConsDecreto = Nothing
            '********************************************************************************************************************
            If LeituraZ = False Then
                Desconto = 0
                Total = Unitario
            End If
            '********************************************************************************************************************
            '********************************************* ESTGEMSITEM **********************************************************
            '********************************************************************************************************************
            SqlLdrBuf = 3
            For SqlLdrCol = 1 To SqlLdrNome(0, SqlLdrBuf)
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Registro") Then SqlLdrCpo = MFormat(Registro, "########"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Produto") Then SqlLdrCpo = Produto: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Quantidade") Then SqlLdrCpo = MFormat(Quantidade, "99999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Unitario") Then SqlLdrCpo = MFormat(Unitario, "9999999999#.####"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Icms") Then SqlLdrCpo = MFormat(Icms, "99#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Desconto") Then SqlLdrCpo = MFormat(Desconto, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("BaseIcms") Then SqlLdrCpo = MFormat(BaseIcms, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Reducao") Then SqlLdrCpo = MFormat(Reducao, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Custo") Then SqlLdrCpo = MFormat(Custo, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Nome") Then SqlLdrCpo = Nome: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Unidade") Then SqlLdrCpo = Unidade: Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Total") Then SqlLdrCpo = MFormat(Total, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Sequencia") Then SqlLdrCpo = MFormat(0, "##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("PisBase") Then SqlLdrCpo = MFormat(PisBase, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Pis") Then SqlLdrCpo = MFormat(PisBase, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("CofinsBase") Then SqlLdrCpo = MFormat(CofinsBase, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Cofins") Then SqlLdrCpo = MFormat(Cofins, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("Decreto") Then SqlLdrCpo = Vinculo_ProdutoDecreto(Produto, Data): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                '********************************************************************************************************************
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("ValorSt") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("BaseSt") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("ICMSST") Then SqlLdrCpo = MFormat(0, "999999#.###"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                '********************************************************************************************************************
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("BaseIcmsSt") Then SqlLdrCpo = MFormat(BaseIcmsSt, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                If SqlLdrNome(SqlLdrCol, SqlLdrBuf) = UCase("IcmsSt") Then SqlLdrCpo = MFormat(IcmsSt, "999999999999#.##"): Call SqlLdr(SqlLdrBuf, SqlLdrCpo, SqlLdrCol): GoTo 3000
                '********************************************************************************************************************
3000
            Next SqlLdrCol
            '********************************************************************************************************************
        End If
    Next A
    Return
End Sub
Private Sub ImportarBr500()
    Arq = "F:\SOCIR32\EXPORTAD\MOV0A111.MOV"
    '****************************************************************************************************************************
    If Not (ArquivExiste(Arq)) Then
        MsgBox "Não Existe o Arquivo : " + Arq, vbCritical, "Atenção  ! ! !"
        Exit Sub
    End If
    '****************************************************************************************************************************
    Loja = TblWorkEmp("Empresa")
    DataBase = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM VendaEcf WHERE Empresa = " + MSqlStr(Loja) + " AND Data = " + MSqlDat(DataBase)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Set TblCons = Nothing
        Screen.MousePointer = 0
        Me.Hide: Msg = MsgBox("Já existe Fechamento para esta empresa nesta data, Continuar ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção!"): Me.Show: DoEvents
        If Msg = vbNo Then Exit Sub
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = FileLen(Arq)
    Termometro.Visible = True
    LblNome.Visible = True
    LblLinha.Visible = True
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    CmdImpCancel.Enabled = False
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + Usuariooracle + "." + "VendaOut" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " DROP TABLE " + Usuariooracle + "." + "VendaOutX" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + Usuariooracle + "." + "VendaOut" + Chr(13)
    SQL = SQL + "(Linha      VARCHAR(6)," + Chr(13)
    SQL = SQL + " Codigo     VARCHAR(7)," + Chr(13)
    SQL = SQL + " Ecf        VARCHAR2(2)," + Chr(13)
    SQL = SQL + " Depto      VARCHAR(2)," + Chr(13)
    SQL = SQL + " Quantidade Number(10,3)," + Chr(13)
    SQL = SQL + " Total      Number(16,4))" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + Usuariooracle + "." + "VendaOutX" + Chr(13)
    SQL = SQL + "(Ecf                      VARCHAR(2)," + Chr(13)
    SQL = SQL + " Inicial                  VARCHAR(6)," + Chr(13)
    SQL = SQL + " Final                    VARCHAR(6)," + Chr(13)
    SQL = SQL + " Total                    Number(16,4)," + Chr(13)
    SQL = SQL + " Cancelado                Number(16,4)," + Chr(13)
    SQL = SQL + " Totalizador02            Number(16,4)," + Chr(13)                                         ' 2,16%
    SQL = SQL + " Totalizador03            Number(16,4)," + Chr(13)                                         ' 3,10%
    SQL = SQL + " Totalizador07            Number(16,4)," + Chr(13)
    SQL = SQL + " Totalizador12            Number(16,4)," + Chr(13)
    SQL = SQL + " Totalizador18            Number(16,4)," + Chr(13)
    SQL = SQL + " Totalizador25            Number(16,4)," + Chr(13)
    SQL = SQL + " TotalizadorIsentas       Number(16,4)," + Chr(13)
    SQL = SQL + " TotalizadorOutras        Number(16,4)," + Chr(13)
    SQL = SQL + " TotalizadorSubstituicao  Number(16,4)," + Chr(13)
    SQL = SQL + " TotalizadorNaoTributados Number(16,4)," + Chr(13)
    SQL = SQL + " TotalizadorDescontos     Number(16,4)," + Chr(13)
    SQL = SQL + " TotalizadorCancelamentos Number(16,4)," + Chr(13)
    SQL = SQL + " TotalizadorAcrescimos    Number(16,4))" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Linha = 0
    '****************************************************************************************************************************
    Dim Inicial(99) As String
    Dim Final(99) As String
    Dim Totalizador(99) As Double
    Dim Cancelado(99) As Double
    Dim Totalizador02(99)  As Double                                                               ' 2,16%
    Dim Totalizador03(99)  As Double                                                               ' 3,10%
    Dim Totalizador07(99)  As Double
    Dim Totalizador12(99)  As Double
    Dim Totalizador18(99)  As Double
    Dim Totalizador25(99)  As Double
    Dim TotalizadorIsentas(99)  As Double
    Dim TotalizadorOutras(99)  As Double
    Dim TotalizadorSubstituicao(99)  As Double
    Dim TotalizadorNaoTributados(99) As Double
    Dim TotalizadorDescontos(99)  As Double
    Dim TotalizadorCancelamentos(99)  As Double
    Dim TotalizadorAcrescimos(99)  As Double
    '****************************************************************************************************************************
    For A = 1 To 99
        Inicial(A) = "999999"
        Final(A) = "000000"
        Totalizador(A) = 0
        Cancelado(A) = 0
        Totalizador02(A) = 0                                                                       ' 2,16%
        Totalizador03(A) = 0                                                                       ' 3,10%
        Totalizador07(A) = 0
        Totalizador12(A) = 0
        Totalizador18(A) = 0
        Totalizador25(A) = 0
        TotalizadorIsentas(A) = 0
        TotalizadorOutras(A) = 0
        TotalizadorSubstituicao(A) = 0
        TotalizadorNaoTributados(A) = 0
        TotalizadorDescontos(A) = 0
        TotalizadorCancelamentos(A) = 0
        TotalizadorAcrescimos(A) = 0
    Next A
    '****************************************************************************************************************************
    Arquivo.BeginTrans
    '****************************************************************************************************************************
    Open Arq For Input As #1
    While Not (EOF(1))
        Line Input #1, Wz
        Linha = Linha + 1
        If Mid(Wz, 1, 8) = Format(TblWorkEmp("Data"), "YYYYMMDD") Then
            '********************************************************************************************************************
            LblLinha.Caption = Trim(MFormat(Linha, "######") + " " + Left(Wz, 100))
            DoEvents
            Termometro.Value = Termometro.Value + Len(Wz)
            '********************************************************************************************************************
            '************************************* VENDA ************************************************************************
            '********************************************************************************************************************
            Ecf = MFormat(Mid(Wz, 10, 2), "##")
            Cupom = Mid(Wz, 13, 6)
            '********************************************************************************************************************
            Codigo = Mid(Wz, 43, 5)
            Calcular = 0: WZA = Left(Codigo, 5)
            For AA = 1 To Len(WZA)
                Calcular = Calcular + Val(Mid(WZA, AA, 1)) * (Len(WZA) + 2 - AA)
            Next AA
            DACR = Calcular - Int(Calcular / 11) * 11: DACV = 11 - DACR
            If DACV = 10 Or DACV = 11 Then Calcular = 0 Else Calcular = DACV
            Redutor = Left(Codigo, 5) + "-" + Right(Str(Calcular), 1)
            '********************************************************************************************************************
            SQL = "SELECT Codigo,Departamento FROM CadProduto WHERE Codigo = " + MSqlStr(Redutor)
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            If TblCons.EOF Then
                Codigo = "00000-0"
                Depto = "00"
            Else
                Codigo = TblCons("Codigo")
                Depto = TblCons("Departamento")
            End If
            Set TblCons = Nothing
            '********************************************************************************************************************
            Barra = Mid(Wz, 25, 13)
            Quantidade = Mid(Wz, 48, 9) / 1000
            Total = MVal(Mid(Wz, 93, 13)) / 100 ' - MVal(Mid(Wz, 512, 11)) / 100  '  (VALOR - ABATIMENTO)
            '********************************************************************************************************************
            Trib = Mid(Wz, 186, 1)
            Aliq = Mid(Wz, 186, 2)
            '********************************************************************************************************************
            If Cupom < Inicial(Ecf) Then Inicial(Ecf) = Cupom
            If Cupom > Final(Ecf) Then Final(Ecf) = Cupom
            '********************************************************************************************************************
            Totalizador(Ecf) = Totalizador(Ecf) + Total
            If Not (Trib = "F" Or Trib = "I" Or Trib = "N") And Aliq = "07" Then
                Totalizador07(Ecf) = Totalizador07(Ecf) + Total
            End If
            If Not (Trib = "F" Or Trib = "I" Or Trib = "N") And Aliq = "12" Then
                Totalizador12(Ecf) = Totalizador12(Ecf) + Total
            End If
            If Not (Trib = "F" Or Trib = "I" Or Trib = "N") And Aliq = "18" Then
                Totalizador18(Ecf) = Totalizador18(Ecf) + Total
            End If
            If Not (Trib = "F" Or Trib = "I" Or Trib = "N") And Aliq = "25" Then
                Totalizador25(Ecf) = Totalizador25(Ecf) + Total
            End If
            If Trib = "I" Then TotalizadorIsentas(Ecf) = TotalizadorIsentas(Ecf) + Total
            If Trib = "G" Then TotalizadorOutras(Ecf) = TotalizadorOutras(Ecf) + Total
            If Trib = "F" Then TotalizadorSubstituicao(Ecf) = TotalizadorSubstituicao(Ecf) + Total
            '********************************************************************************************************************
            SQL = "INSERT INTO " + Usuariooracle + "." + "VendaOut (" + Chr(13)
            SQL = SQL + " Linha," + Chr(13)
            SQL = SQL + " Codigo," + Chr(13)
            SQL = SQL + " Ecf," + Chr(13)
            SQL = SQL + " Depto," + Chr(13)
            SQL = SQL + " Quantidade," + Chr(13)
            SQL = SQL + " Total)" + Chr(13)
            SQL = SQL + " VALUES (   " + Chr(13)
            SQL = SQL + MSqlStr(MFormat(Linha, "######")) + "," + Chr(13)
            SQL = SQL + MSqlStr(Codigo) + "," + Chr(13)
            SQL = SQL + MSqlStr(Ecf) + "," + Chr(13)
            SQL = SQL + MSqlStr(Depto) + "," + Chr(13)
            SQL = SQL + MSqlNum(Quantidade) + "," + Chr(13)
            SQL = SQL + MSqlNum(Total) + ")" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
            '********************************************************************************************************************
            LblNome = Trim(Codigo + "-" + Barra)
            DoEvents
            '********************************************************************************************************************
        End If
Proximo:
    Wend
    Close
    '****************************************************************************************************************************
    LblNome = "Aguarde..."
    DoEvents
    '****************************************************************************************************************************
    For A = 1 To 99
        If Totalizador(A) > 0 Then
            Arq = "F:\SOCIR32\EXPORTAD\MOV0A180.MOV"
            '********************************************************************************************************************
            If Not (ArquivExiste(Arq)) Then
                MsgBox "Não Existe o Arquivo : " + Arq, vbCritical, "Atenção  ! ! !"
                Exit Sub
            End If
            '********************************************************************************************************************
            Open Arq For Input As #2
            While Not (EOF(2))
                Line Input #2, Wz
                If Mid(Wz, 1, 8) = Format(TblWorkEmp("Data"), "YYYYMMDD") Then
                    If Mid(Wz, 11, 2) = PFormat(A, "##") Then
                        '********************************************************************************************************
                        '************************************* DESCONTOS ********************************************************
                        '********************************************************************************************************
                        TotalizadorDescontos(A) = MVal(Mid(Wz, 41, 14)) / 100
                        '********************************************************************************************************
                        '************************************* ACRESCIMOS *******************************************************
                        '********************************************************************************************************
                        TotalizadorAcrescimos(A) = 0
                        '********************************************************************************************************
                        '************************************* CANCELADO ********************************************************
                        '********************************************************************************************************
                        TotalizadorCancelamentos(A) = MVal(Mid(Wz, 27, 14)) / 100
                        '********************************************************************************************************
                        '************************************* INICIAL **********************************************************
                        '********************************************************************************************************
                        Inicial(A) = Mid(Wz, 758, 6)
                        '********************************************************************************************************
                        '************************************* FINAL ************************************************************
                        '********************************************************************************************************
                        Final(A) = Mid(Wz, 765, 6)
                        '********************************************************************************************************
            
                        GoTo OkkResumo
                    End If
                End If
            Wend
OkkResumo:
            Close #2
            '********************************************************************************************************************
            SQL = "INSERT INTO " + Usuariooracle + "." + "VendaOutX (" + Chr(13)
            SQL = SQL + " Ecf," + Chr(13)
            SQL = SQL + " Inicial," + Chr(13)
            SQL = SQL + " Final," + Chr(13)
            SQL = SQL + " Total," + Chr(13)
            SQL = SQL + " Cancelado," + Chr(13)
            SQL = SQL + " Totalizador02," + Chr(13)
            SQL = SQL + " Totalizador03," + Chr(13)
            SQL = SQL + " Totalizador07," + Chr(13)
            SQL = SQL + " Totalizador12," + Chr(13)
            SQL = SQL + " Totalizador18," + Chr(13)
            SQL = SQL + " Totalizador25," + Chr(13)
            SQL = SQL + " TotalizadorIsentas," + Chr(13)
            SQL = SQL + " TotalizadorOutras," + Chr(13)
            SQL = SQL + " TotalizadorSubstituicao," + Chr(13)
            SQL = SQL + " TotalizadorNaoTributados," + Chr(13)
            SQL = SQL + " TotalizadorDescontos," + Chr(13)
            SQL = SQL + " TotalizadorCancelamentos," + Chr(13)
            SQL = SQL + " TotalizadorAcrescimos)" + Chr(13)
            SQL = SQL + " VALUES (   " + Chr(13)
            SQL = SQL + MSqlStr(MFormat(A, "##")) + "," + Chr(13)
            SQL = SQL + MSqlStr(Inicial(A)) + "," + Chr(13)
            SQL = SQL + MSqlStr(Final(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(Totalizador(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(Cancelado(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(Totalizador02(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(Totalizador03(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(Totalizador07(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(Totalizador12(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(Totalizador18(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(Totalizador25(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(TotalizadorIsentas(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(TotalizadorOutras(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(TotalizadorSubstituicao(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(TotalizadorNaoTributados(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(TotalizadorDescontos(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(TotalizadorCancelamentos(A)) + "," + Chr(13)
            SQL = SQL + MSqlNum(TotalizadorAcrescimos(A)) + ")" + Chr(13)
            AbreTabela.SqlSELECT (SQL)
        End If
    Next A
    '****************************************************************************************************************************
    Arquivo.CommitTrans
    '****************************************************************************************************************************
    Termometro.Visible = False
    LblNome.Visible = False
    LblLinha.Visible = False
    '****************************************************************************************************************************
    LblNome = ""
    LblLinha = ""
    '****************************************************************************************************************************
    ImportarOut
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Me.Hide
    MsgBox "REGISTROS GERADOS:" + Chr(13) + Chr(13) + MsLista, vbExclamation, "Atenção  ! ! !"
    '****************************************************************************************************************************
    Unload Me
End Sub
Private Sub ImportarEConect()
    '****************************************************************************************************************************
    Loja = TblWorkEmp("Empresa")
    DataBase = Format(TblWorkEmp("Data"), "DD/MM/YYYY")
    '****************************************************************************************************************************
    SQL = "SELECT Registro FROM VendaEcf WHERE Empresa = " + MSqlStr(Loja) + " AND Data = " + MSqlDat(DataBase)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        Set TblCons = Nothing
        Screen.MousePointer = 0
        Me.Hide: Msg = MsgBox("Já existe Fechamento para esta empresa nesta data, Continuar ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção!"): Me.Show: DoEvents
        If Msg = vbNo Then Exit Sub
    End If
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT Cep.Uf AS Uf" + Chr(13)
    SQL = SQL + " FROM CadEmpresa,Cep" + Chr(13)
    SQL = SQL + " WHERE CadEmpresa.Cep=Cep.Codigo" + Chr(13)
    SQL = SQL + " AND CadEmpresa.Codigo=" + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    UF = TblCons("Uf")
    Set TblCons = Nothing
    '****************************************************************************************************************************
    Termometro.Visible = True
    LblNome.Visible = True
    '****************************************************************************************************************************
    CmdImpOK.Enabled = False
    CmdImpCancel.Enabled = False
    '****************************************************************************************************************************
    Dim Cpo(99) As String
    Dim CpoDad As String
    Dim CpoMas(99) As String
    Dim CpoTxt(99) As String
    Dim CpoOk As Boolean
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    SQL = "SELECT Max(Registro) AS Registro FROM VendaEcf"
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblVendaEcf = AbreTabela.SqlSELECT(SQL)
    If IsNull(TblVendaEcf("Registro")) Then
        Registro = TblWorkEmp("Empresa") + "000000"
    Else
        Registro = CStr(Val(TblVendaEcf("Registro")))
    End If
    Set TblVendaEcf = Nothing
    '****************************************************************************************************************************
    SQL = " SELECT * FROM TB_BDC_MAPA_RESUMO " + Chr(13)
    SQL = SQL + " WHERE NUMERO_LOJA = " + CStr(MVal(TblWorkEmp("Empresa"))) + Chr(13)
    SQL = SQL + " AND   DATA_MOVIMENTO  =  " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
    SQL = SQL + " AND   VENDA_BRUTA > " + MSqlNum(0)
    SQL = SQL + " ORDER BY DATA_MOVIMENTO,NUMERO_PDV"
    '****************************************************************************************************************************
    Registros = PSqlCount(SQL)
    '****************************************************************************************************************************
    MsLista = ""
    '****************************************************************************************************************************
    If Registros <> 0 Then
        Termometro.Visible = True
        Termometro.Min = 0
        Termometro.Value = 0
        Termometro.Max = Registros
    Else
        Me.Hide
        Screen.MousePointer = 0
        MsgBox "Não existe Lançamentos para serem efetivados", vbExclamation, "Atenção ..."
        Exit Sub
    End If
    '****************************************************************************************************************************
    Set TblConsVendasEcf = AbreTabela.SqlSELECT(SQL)
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    '****************************************************************************************************************************
    While Not (TblConsVendasEcf.EOF)
        '************************************************************************************************************************
        Termometro.Value = Termometro.Value + 1: DoEvents
        '************************************************************************************************************************
        Registro = PFormat(Registro + 1, "########")
        MsLista = MsLista + Registro + Chr(13)
        '************************************************************************************************************************
        Empresa = TblWorkEmp("Empresa")
        Data = TblConsVendasEcf("DATA_MOVIMENTO")
        TipoMovimento = "001"
        Cfop = "5102"
        Ecf = PFormat(TblConsVendasEcf("NUMERO_PDV"), "##")
        Desconto = 0
        DescontoRateio = TblConsVendasEcf("DESCONTO")

        ValorContabil = TblConsVendasEcf("VENDA_BRUTA")
        ValorTotal = TblConsVendasEcf("VENDA_BRUTA") - TblConsVendasEcf("DESCONTO")
        Observacao = "GERADO BASE INTEGRAÇÃO E-CONECT"
        Icms = 0
        Icms = Icms + MVal(TblConsVendasEcf("VALOR_IMPOSTO_01"))
        Icms = Icms + MVal(TblConsVendasEcf("VALOR_IMPOSTO_02"))
        Icms = Icms + MVal(TblConsVendasEcf("VALOR_IMPOSTO_03"))
        Icms = Icms + MVal(TblConsVendasEcf("VALOR_IMPOSTO_04"))
        Icms = Icms + MVal(TblConsVendasEcf("VALOR_IMPOSTO_05"))
        Icms = Icms + MVal(TblConsVendasEcf("VALOR_IMPOSTO_06"))
        Icms = Icms + MVal(TblConsVendasEcf("VALOR_IMPOSTO_07"))
        Icms = Icms + MVal(TblConsVendasEcf("VALOR_IMPOSTO_08"))
        Icms = Icms + MVal(TblConsVendasEcf("VALOR_IMPOSTO_09"))
        Icms = Icms + MVal(TblConsVendasEcf("VALOR_IMPOSTO_10"))
        BaseIcms = 0
        BaseIcms = BaseIcms + MVal(TblConsVendasEcf("BASE_IMPOSTO_01"))
        BaseIcms = BaseIcms + MVal(TblConsVendasEcf("BASE_IMPOSTO_02"))
        BaseIcms = BaseIcms + MVal(TblConsVendasEcf("BASE_IMPOSTO_03"))
        BaseIcms = BaseIcms + MVal(TblConsVendasEcf("BASE_IMPOSTO_04"))
        BaseIcms = BaseIcms + MVal(TblConsVendasEcf("BASE_IMPOSTO_05"))
        BaseIcms = BaseIcms + MVal(TblConsVendasEcf("BASE_IMPOSTO_06"))
        BaseIcms = BaseIcms + MVal(TblConsVendasEcf("BASE_IMPOSTO_07"))
        BaseIcms = BaseIcms + MVal(TblConsVendasEcf("BASE_IMPOSTO_08"))
        BaseIcms = BaseIcms + MVal(TblConsVendasEcf("BASE_IMPOSTO_09"))
        BaseIcms = BaseIcms + MVal(TblConsVendasEcf("BASE_IMPOSTO_10"))
        '****************************************************************************************************************************
        EstoqueOk = ""
        CANCELADOOK = ""
        UsuarioCadastro = Usuariooracle
        IcmsSt = 0
        BaseIcmsSt = MVal(TblConsVendasEcf("SUBSTITUICAO"))
        RegFiscal = ""
        ConferidoOk = ""
        Cancelado = MVal(TblConsVendasEcf("CANCELADO"))
        Inicial = PFormat(MVal(TblConsVendasEcf("CONTADOR_INICIAL")), "######")
        Final = PFormat(MVal(TblConsVendasEcf("CONTADOR_FINAL")), "######")
        BloqueioFinal = ""
        RegContabil = ""
        GemsOk = ""
        GerencialOk = ""
        Comissao = 0
        ValorGlobal = 0
        Associado = "0000"
        GemsGerencialOk = ""
        '****************************************************************************************************************************
        NCpo = 0
        NCpo = NCpo + 1: Cpo(NCpo) = "Registro": CpoTxt(NCpo) = Registro: CpoMas(NCpo) = "########"
        '********************************************* CADASTRO 1 *******************************************************************
        NCpo = NCpo + 1: Cpo(NCpo) = "Empresa": CpoTxt(NCpo) = Empresa: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Data": CpoTxt(NCpo) = Data: CpoMas(NCpo) = "##/##/####"
        NCpo = NCpo + 1: Cpo(NCpo) = "TipoMovimento": CpoTxt(NCpo) = TipoMovimento: CpoMas(NCpo) = "###"
        NCpo = NCpo + 1: Cpo(NCpo) = "Cfop": CpoTxt(NCpo) = Cfop: CpoMas(NCpo) = "####"
        NCpo = NCpo + 1: Cpo(NCpo) = "Ecf": CpoTxt(NCpo) = Ecf: CpoMas(NCpo) = "##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Desconto": CpoTxt(NCpo) = Desconto: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorContabil": CpoTxt(NCpo) = ValorContabil: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorTotal": CpoTxt(NCpo) = ValorTotal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Observacao": CpoTxt(NCpo) = Observacao: CpoMas(NCpo) = "A255"
        NCpo = NCpo + 1: Cpo(NCpo) = "Icms": CpoTxt(NCpo) = Icms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcms": CpoTxt(NCpo) = BaseIcms: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "EstoqueOk": CpoTxt(NCpo) = EstoqueOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "CanceladoOk": CpoTxt(NCpo) = CANCELADOOK: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "UsuarioCadastro": CpoTxt(NCpo) = UsuarioCadastro: CpoMas(NCpo) = "A30"
        NCpo = NCpo + 1: Cpo(NCpo) = "IcmsST": CpoTxt(NCpo) = IcmsSt: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "BaseIcmsST": CpoTxt(NCpo) = BaseIcmsSt: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "RegFiscal": CpoTxt(NCpo) = RegFiscal: CpoMas(NCpo) = "A20"
        NCpo = NCpo + 1: Cpo(NCpo) = "ConferidoOk": CpoTxt(NCpo) = ConferidoOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "Cancelado": CpoTxt(NCpo) = Cancelado: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Inicial": CpoTxt(NCpo) = Inicial: CpoMas(NCpo) = "######"
        NCpo = NCpo + 1: Cpo(NCpo) = "Final": CpoTxt(NCpo) = Final: CpoMas(NCpo) = "######"
        NCpo = NCpo + 1: Cpo(NCpo) = "BloqueioFinal": CpoTxt(NCpo) = BloqueioFinal: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "RegContabil": CpoTxt(NCpo) = RegContabil: CpoMas(NCpo) = "A10"
        NCpo = NCpo + 1: Cpo(NCpo) = "GemsOk": CpoTxt(NCpo) = GemsOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "GerencialOk": CpoTxt(NCpo) = GerencialOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "Comissao": CpoTxt(NCpo) = Comissao: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "ValorGlobal": CpoTxt(NCpo) = ValorGlobal: CpoMas(NCpo) = "999999999999#.##"
        NCpo = NCpo + 1: Cpo(NCpo) = "Associado": CpoTxt(NCpo) = Associado: CpoMas(NCpo) = "####"
        NCpo = NCpo + 1: Cpo(NCpo) = "GemsGerencialOk": CpoTxt(NCpo) = GemsGerencialOk: CpoMas(NCpo) = "A1"
        NCpo = NCpo + 1: Cpo(NCpo) = "DescontoRateio": CpoTxt(NCpo) = DescontoRateio: CpoMas(NCpo) = "999999999999#.##"
        '****************************************************************************************************************************
        SQL = "INSERT INTO VendaEcf(" + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                SQL = SQL + Cpo(A)
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        SQL = SQL + "VALUES( " + Chr(13)
        CpoOk = False
        For A = 1 To NCpo
            If Trim(CpoTxt(A)) <> "" Then
                If CpoOk = True Then SQL = SQL + " , " + Chr(13)
                CpoOk = True
                If Not (Left(CpoMas(A), 1) = "A" Or CpoMas(A) = "##/##/####") Then
                    MascTip = CpoMas(A): MascCpo = CpoTxt(A): Mascara
                    CpoDad = AspTip + Trim(MascRet) + AspTip
                    SQL = SQL + CpoDad
                End If
                If Left(CpoMas(A), 1) = "A" Then
                    CpoTxt(A) = Left(CpoTxt(A), Val(Mid(CpoMas(A), 2)))
                    CpoDad = AspTip + CpoTxt(A) + AspTip
                    SQL = SQL + CpoDad
                End If
                If CpoMas(A) = "##/##/####" Then
                    MascMsg = "Nao": MascTip = "##/##/####": MascCpo = CpoTxt(A): Mascara
                    CpoDad = MascRetSql
                    SQL = SQL + CpoDad
                End If
            End If
        Next A
        SQL = SQL + " )" + Chr(13)
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        SQL = " INSERT INTO VendaEcfProd (" + Chr(13)
        SQL = SQL + " Registro" + ", " + Chr(13)
        SQL = SQL + " Produto" + ", " + Chr(13)
        SQL = SQL + " Quantidade" + ", " + Chr(13)
        SQL = SQL + " Unitario" + ", " + Chr(13)
        SQL = SQL + " Total" + ") " + Chr(13)
        SQL = SQL + " SELECT" + Chr(13)
        SQL = SQL + " " + MSqlStr(PFormat(Registro, "########")) + "," + Chr(13)
        SQL = SQL + " REPLACE(TRIM(TO_CHAR(CODIGO_PRODUTO/10,'00000.0')),'.','-')" + "," + Chr(13)
        SQL = SQL + " SUM(QUANTIDADE)" + "," + Chr(13)
        SQL = SQL + " TRUNC(SUM(TOTAL-AJUSTE_NEGATIVO+AJUSTE_POSITIVO)/SUM(QUANTIDADE),4)" + "," + Chr(13)
        SQL = SQL + " SUM(TOTAL-AJUSTE_NEGATIVO+AJUSTE_POSITIVO)" + Chr(13)
        SQL = SQL + " FROM TB_BDC_DETALHE_CUPOM" + Chr(13)
        SQL = SQL + " WHERE DATA_VENDA = " + MSqlDat(TblWorkEmp("Data")) + Chr(13)
        SQL = SQL + " AND   NUMERO_LOJA = " + MSqlNum(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + " AND   SITUACAO_DETALHE = 1" + Chr(13)
        SQL = SQL + " AND   NUMERO_PDV = " + MSqlNum(Ecf) + Chr(13)
        SQL = SQL + " GROUP BY REPLACE(TRIM(TO_CHAR(CODIGO_PRODUTO/10,'00000.0')),'.','-')"
        AbreTabela.SqlSELECT (SQL)
        '****************************************************************************************************************************
        For A_Loop = 1 To 12
            If A_Loop <= 10 Then
                If Not (EmpresaUF = "MT" And A_Loop = 6) Then
                    Tot_Anal = MVal(TblConsVendasEcf("BASE_IMPOSTO_" + PFormat(A_Loop, "##"))) + MVal(TblConsVendasEcf("ALIQUOTA_IMPOSTO_" + PFormat(A_Loop, "##"))) + MVal(TblConsVendasEcf("VALOR_IMPOSTO_" + PFormat(A_Loop, "##")))
                    Tot_Base = MVal(TblConsVendasEcf("BASE_IMPOSTO_" + PFormat(A_Loop, "##")))
                    Tot_Aliq = MVal(TblConsVendasEcf("ALIQUOTA_IMPOSTO_" + PFormat(A_Loop, "##")))
                End If
                If EmpresaUF = "MT" And A_Loop = 6 Then
                     Tot_Anal = MVal(TblConsVendasEcf("BASE_IMPOSTO_" + PFormat(A_Loop, "##"))) + MVal(TblConsVendasEcf("ALIQUOTA_IMPOSTO_" + PFormat(A_Loop, "##"))) + MVal(TblConsVendasEcf("VALOR_IMPOSTO_" + PFormat(A_Loop, "##")))
                     Tot_Base = MVal(TblConsVendasEcf("BASE_IMPOSTO_" + PFormat(A_Loop, "##")))
                     Tot_Aliq = 0
                End If
            End If
            If A_Loop = 11 Then
              Tot_Anal = MVal(TblConsVendasEcf("NAO_TRIBUTADO")) + MVal(TblConsVendasEcf("ISENTO"))
              Tot_Base = Tot_Anal
              Tot_Aliq = 0
            End If
            If A_Loop = 12 Then
               Tot_Anal = MVal(TblConsVendasEcf("SUBSTITUICAO"))
               Tot_Base = Tot_Anal
               Tot_Aliq = 0
            End If
            If Tot_Anal > 0 Then
                '********************************************************************************************************************
                Produto = ""
                '********************************************************************************************************************
                If A_Loop <= 10 Then
                    If Not (EmpresaUF = "MT" And A_Loop = 6) Then
                        If MVal(TblConsVendasEcf("ALIQUOTA_IMPOSTO_" + PFormat(A_Loop, "##"))) = 2.16 Then Produto = "30006-3"   '  2,16%
                        If MVal(TblConsVendasEcf("ALIQUOTA_IMPOSTO_" + PFormat(A_Loop, "##"))) = 3.1 Then Produto = "30007-1"    '  3,10%
                        If MVal(TblConsVendasEcf("ALIQUOTA_IMPOSTO_" + PFormat(A_Loop, "##"))) = 7 Then Produto = "30002-0"      '  7%
                        If MVal(TblConsVendasEcf("ALIQUOTA_IMPOSTO_" + PFormat(A_Loop, "##"))) = 12 Then Produto = "30003-9"     ' 12%
                        If MVal(TblConsVendasEcf("ALIQUOTA_IMPOSTO_" + PFormat(A_Loop, "##"))) = 18 Then Produto = "30001-2"     ' 18%
                        If MVal(TblConsVendasEcf("ALIQUOTA_IMPOSTO_" + PFormat(A_Loop, "##"))) = 25 Then Produto = "30004-7"     ' 25%
                    End If
                    If EmpresaUF = "MT" And A_Loop = 6 Then
                        Produto = "30010-1"                                                                                      ' GARANTIDO OUTRAS
                    End If
                End If
                If A_Loop = 11 Then
                   Produto = "30000-4"                                                                                           ' NAO TRIB + ISENTO
                End If
                If A_Loop = 12 Then
                   Produto = "30005-5"                                                                                           ' ST
                End If
                '********************************************************************************************************************
                If Produto = "" And Tot_Base <> 0 Then
                    DoEvents
                    Ms = "Não existe a ALIQUOTA " + CStr(MVal(TblConsVendasEcf("ALIQUOTA_IMPOSTO_" + PFormat(A_Loop, "##")))) + "% Cadastrada ..."
                    MsgBox Ms, vbCritical, "Atenção ! ! !"
                    DoEvents
                    GoTo 1000
                End If
                '********************************************************************************************************************
                SQL = "SELECT Nome,Unidade, Situacao, CustoFinal , Ipi, Icm, Departamento,Decreto FROM CadProduto WHERE Codigo = " + MSqlStr(Produto)
                Set TblCons = AbreTabela.SqlSELECT(SQL)
                If TblCons.EOF Then
                    Set TblCons = Nothing
                    GoTo 1000
                End If
                '********************************************************************************************************************
                Unidade = "un"
                STributaria = TblCons("Situacao")
                Departamento = TblCons("Departamento")
                Decreto = TblCons("Decreto")
                Situacao = TblCons("Situacao")
                Nome = TblCons("Nome")
                Set TblCons = Nothing
                '********************************************************************************************************************
                SQL = "SELECT * FROM LivSTributaria WHERE Codigo = " + MSqlStr(Situacao)
                Set TblConsLivSTributaria = AbreTabela.SqlSELECT(SQL)
                TipoSTrib = TblConsLivSTributaria("Tipo")
                If TipoSTrib <> "ST" Then
                    Chave = Decreto + "-" + UF + "-" + Cfop
                Else
                    If Right(Cfop, 3) = "152" Then
                        Chave = Decreto + "-" + UF + "-" + Left(Cfop, 1) + "409"
                    Else
                        Chave = Decreto + "-" + UF + "-" + Left(Cfop, 1) + "411"
                    End If
                End If
                '********************************************************************************************************************
                SQL = "SELECT * FROM LivDepartamento WHERE Chave = " + MSqlStr(Chave)
                Set TblConsDecreto = AbreTabela.SqlSELECT(SQL)
                If TblConsDecreto.EOF Then
                    DoEvents
                    Ms = Produto + " " + Nome + Chr(13) + Chr(13)
                    Ms = Ms + "Não existe a CHAVE " + Chave + Chr(13) + Chr(13)
                    Ms = Ms + " no Departamentos Fiscais/Decretos"
                    MsgBox Ms, vbCritical, "Atenção ! ! !"
                    DoEvents
                    Icms = 0
                    BasedeCalculoIcms = 0
                    BasedeCalculoIpi = 0
                    Reducao = 0
                Else
                    Icms = TblConsDecreto("IcmsAliquota")
                    BasedeCalculoIcms = TblConsDecreto("IcmsBase")
                    Reducao = 100 - BasedeCalculoIcms
                End If
                '********************************************************************************************************************
                'NAO CALCULA REDUÇÃO
                '********************************************************************************************************************
                Reducao = 0
                Total = Tot_Base
                Unitario = Total
                Quantidade = 1
                PisBase = 0
                Pis = 0
                CofinsBase = 0
                Cofins = 0
                CofinsBase = 0
                Desconto = 0
                BaseIcmsSt = 0
                ValorIcmsSt = 0
                '********************************************************************************************************************
                Set TblConsDecreto = Nothing
                '********************************************************************************************************************
                If Tot_Base > 0 Then
                    SQL = "INSERT INTO VendaEcfItem (" + Chr(13)
                    SQL = SQL + "Registro," + Chr(13)
                    SQL = SQL + "Produto," + Chr(13)
                    SQL = SQL + "Nome," + Chr(13)
                    SQL = SQL + "Unidade," + Chr(13)
                    SQL = SQL + "Quantidade," + Chr(13)
                    SQL = SQL + "Unitario," + Chr(13)
                    SQL = SQL + "Total," + Chr(13)
                    SQL = SQL + "Icms," + Chr(13)
                    SQL = SQL + "Desconto," + Chr(13)
                    SQL = SQL + "BaseIcms," + Chr(13)
                    SQL = SQL + "Reducao," + Chr(13)
                    SQL = SQL + "Custo," + Chr(13)
                    SQL = SQL + "Decreto," + Chr(13)
                    SQL = SQL + "BaseIcmsSt," + Chr(13)
                    SQL = SQL + "ValorIcmsSt)" + Chr(13)
                    SQL = SQL + "Values (" + Chr(13)
                    SQL = SQL + " " + MSqlStr(PFormat(Registro, "########")) + "," + Chr(13)                                 ' Registro
                    SQL = SQL + MSqlStr(Produto) + "," + Chr(13)                                                             ' Produto
                    SQL = SQL + MSqlStr(Nome) + "," + Chr(13)                                                                ' Nome
                    SQL = SQL + MSqlStr(Unidade) + "," + Chr(13)                                                             ' Unidade
                    SQL = SQL + MSqlNum(Quantidade) + "," + Chr(13)                                                          ' Quantidade
                    SQL = SQL + MSqlNum(Unitario) + "," + Chr(13)                                                            ' Unitario
                    SQL = SQL + MSqlNum(Tot_Base) + "," + Chr(13)                                                            ' Total
                    SQL = SQL + MSqlNum(Tot_Aliq) + "," + Chr(13)                                                            ' Icms
                    SQL = SQL + MSqlNum(0) + "," + Chr(13)                                                                   ' Desconto
                    SQL = SQL + MSqlNum(Tot_Base) + "," + Chr(13)                                                            ' BaseIcms
                    SQL = SQL + MSqlNum(Reducao) + "," + Chr(13)                                                             ' Reducao
                    SQL = SQL + MSqlNum(Total) + "," + Chr(13)                                                               ' Custo
                    SQL = SQL + MSqlStr(Decreto) + "," + Chr(13)                                                             ' Decreto
                    SQL = SQL + MSqlNum(BaseIcmsSt) + "," + Chr(13)                                                           ' BaseIcmsSt
                    SQL = SQL + MSqlNum(ValorIcmsSt) + ")"                                                                    ' ValorIcmSt
                    AbreTabela.SqlSELECT (SQL)
                End If
            End If
1000
       Next A_Loop
        '****************************************************************************************************************************
        TblConsVendasEcf.MoveNext
    Wend
    Set TblConsVendasEcf = Nothing
    '****************************************************************************************************************************
    Screen.MousePointer = 0
    '****************************************************************************************************************************
    Me.Hide
    MsgBox "REGISTROS GERADOS:" + Chr(13) + Chr(13) + MsLista, vbExclamation, "Atenção  ! ! !"
    '****************************************************************************************************************************
    Unload Me
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub

