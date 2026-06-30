VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "threed32.ocx"
Object = "{CC1E317A-3102-11D1-816E-00A024E95548}#5.0#0"; "Vbuprogress.ocx"
Begin VB.Form FrmCadClienteCnpjIe 
   Caption         =   "Verificador de Cep, Cnpj e Ie Irregular de Clientes"
   ClientHeight    =   5970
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
   Icon            =   "FrmCadClienteCnpjIe.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   5970
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   5955
      Left            =   30
      TabIndex        =   0
      Top             =   0
      Width           =   11415
      Begin Threed.SSOption OptOpcao 
         Height          =   345
         Index           =   0
         Left            =   5000
         TabIndex        =   4
         Top             =   4500
         Width           =   1245
         _Version        =   65536
         _ExtentX        =   2196
         _ExtentY        =   609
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
      Begin VBUProgressBarControl.VBUProgress Termometro 
         Height          =   405
         Left            =   250
         Top             =   3630
         Width           =   10860
         _ExtentX        =   19156
         _ExtentY        =   714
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
         Picture         =   "FrmCadClienteCnpjIe.frx":08CA
         FillStyle       =   1
      End
      Begin VB.CommandButton CmdCancel 
         Caption         =   "&Cancelar"
         Height          =   825
         Left            =   6570
         TabIndex        =   3
         Top             =   4680
         Width           =   3615
      End
      Begin VB.CommandButton CmdOk 
         Caption         =   "&Ok"
         Height          =   825
         Left            =   870
         TabIndex        =   2
         Top             =   4680
         Width           =   3615
      End
      Begin VB.ListBox Lista 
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
         Height          =   2865
         Left            =   300
         TabIndex        =   1
         Top             =   420
         Width           =   10815
      End
      Begin Threed.SSOption OptOpcao 
         Height          =   345
         Index           =   1
         Left            =   5000
         TabIndex        =   5
         Top             =   5000
         Width           =   1245
         _Version        =   65536
         _ExtentX        =   2196
         _ExtentY        =   609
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
      End
      Begin Threed.SSOption OptOpcao 
         Height          =   345
         Index           =   2
         Left            =   5000
         TabIndex        =   6
         Top             =   5500
         Width           =   2595
         _Version        =   65536
         _ExtentX        =   4577
         _ExtentY        =   609
         _StockProps     =   78
         Caption         =   "Somente Movimentado no Mês"
         ForeColor       =   255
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
Attribute VB_Name = "FrmCadClienteCnpjIe"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub Form_Load()
    ServerOk = "OK"
    '****************************************
    GeraNomeTabelaDestinatario
    '****************************************
    Me.Height = 6885
    Me.Width = 11393
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 930
    Termometro.Visible = False
    Me.Caption = "Verificador de Cep, Cnpj e Ie Irregular de " + Replace(TabelaDestinatario, "Cad", "") + "s"
    
End Sub
Private Sub CmdOk_Click()
    Screen.MousePointer = vbHourglass
    Arq = "C:\LINNER\CNPJIE.TXT"
    Open Arq For Output As #1
    Print #1, "---------------------------------------------------------------------------------------------------------------------------------------------------------------------"
    Print #1, "CODIGO     SUPERUS ATIVO NOME DO DESTINATARIO             CEP    CIDADE                    UF CNPJ               SITUAÇÃO     INSCR.ESTADUAL     SITUAÇÃO            "
    Print #1, "---------------------------------------------------------------------------------------------------------------------------------------------------------------------"
    SQL = " SELECT COUNT(*) FROM " + TabelaDestinatario + " D"
    If OptOpcao(1).Value = True Then SQL = SQL + " WHERE ATIVO IS NOT NULL"
    If OptOpcao(2).Value = True Then
       SQL = SQL + " WHERE D.Codigo IN (SELECT Destinatario FROM VendaPedido WHERE DataPedido BETWEEN " + MsqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + ")"
    End If
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Termometro.Min = 0
    Termometro.Value = 0
    Termometro.Max = TblCons(0) + 1
    Termometro.Visible = True
    SQL = " SELECT  D.Codigo," + Chr(13)
    SQL = SQL + " LPAD(CodPessoas.Pessoas,10,' ') AS Superus," + Chr(13)
    SQL = SQL + " D.FisJur," + Chr(13)
    SQL = SQL + " D.FisJur," + Chr(13)
    SQL = SQL + " D.Ativo," + Chr(13)
    SQL = SQL + " D.Nome," + Chr(13)
    SQL = SQL + " D.CnpjCpf," + Chr(13)
    SQL = SQL + " D.IeRg," + Chr(13)
    SQL = SQL + " D.Cep," + Chr(13)
    SQL = SQL + " TRIM(Cep.Nome) AS Cidade," + Chr(13)
    SQL = SQL + " Cep.UF FROM " + TabelaDestinatario + " D," + Chr(13)
    SQL = SQL + " Cep," + Chr(13)
    SQL = SQL + " CodPessoas" + Chr(13)
    SQL = SQL + " WHERE D.Codigo=CodPessoas.Codigo" + Chr(13)
    SQL = SQL + " AND   D.Cep=Cep.Codigo  " + Chr(13)
    SQL = SQL + " AND   CodPessoas.Tipo = 'DES'" + Chr(13)
    If OptOpcao(1).Value = True Then SQL = SQL + " AND ATIVO IS NOT NULL"
    If OptOpcao(2).Value = True Then
       SQL = SQL + " AND D.Codigo IN (SELECT Destinatario FROM VendaPedido WHERE DataPedido BETWEEN " + MsqlDat(MDataPri(TblWorkEmp("Data"))) + " AND " + MsqlDat(MDataUlt(TblWorkEmp("Data"))) + ")"
    End If
    SQL = SQL + " ORDER BY Nome"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    Lista.Clear
    While Not (TblCons.EOF)
        If TblCons("Ativo") = "X" Then
           Ativo = "X"
        Else
            Ativo = " "
        End If
        Termometro.Value = Termometro.Value + 1
        
        If Left(TblCons("Cep") + Space(8), 8) = "00000000" Then
           CepNome = "IRREGULAR"
        Else
             CepNome = MNull(TblCons("Cidade"))
        End If
        GetCgcCpf = MNull(TblCons("CnpjCpf"))
        If Mid(MNull(TblCons("CnpjCpf")), 3, 1) = "." Or Mid(MNull(TblCons("CnpjCpf")), 4, 1) = "." Then
            MsgInvCgcCpf = True
            CnpjInvalidoMens = True
            ValidarCgcCpf
        Else
            InvCgcCpf = True
        End If
        IeUf = MNull(TblCons("Uf"))
        IeIns = MNull(TblCons("IeRg"))
        IeInvalidoMens = True
        IeInvalido = False
        If TblCons("FisJur") = "J" And Trim(IeIns) <> "ISENTO" Then
            ValidarIE
        End If
        If MVal(TblCons("Cep")) = 0 Or InvCgcCpf = True Or IeInvalido = True Then
           If InvCgcCpf = True Or Trim(TblCons("CnpjCpf")) = "00.000.000/0000-00" Then
              Cnpj = Left(TblCons("CnpjCpf") + Space(19), 19) + "IRREGULAR"
           Else
              Cnpj = Left(TblCons("CnpjCpf") + Space(19), 19) + "         "
           End If
           If IeInvalido = True Then
              IE = Left(IeIns + Space(19), 19) + "IRREGULAR"
           Else
              IE = Left(IeIns + Space(19), 19) + "         "
           End If
           Lista.AddItem (TblCons("Codigo") + " " + TblCons("Superus") + "   " + Ativo + "   " + Left(TblCons("Nome") + Space(30), 30) + " " + Left(TblCons("Cep") + Space(8), 8) + " " + Left(CepNome + Space(25), 25) + " " + Left(TblCons("UF") + Space(3), 3))
           Print #1, TblCons("Codigo") + " " + TblCons("Superus") + "   " + Ativo + "   " + Left(TblCons("Nome") + Space(30), 30) + " " + Left(TblCons("Cep") + Space(8), 8) + " " + Left(CepNome + Space(25), 25) + " " + Left(TblCons("UF") + Space(3), 3) + Cnpj + "    " + IE
        End If
        TblCons.MoveNext
    Wend
    Print #1, "---------------------------------------------------------------------------------------------------------------------------------------------------------------------"
    Termometro.Value = Termometro.Max
    Set TblCons = Nothing
    Termometro.Visible = False
    Screen.MousePointer = 0
    Close #1
    Arq = Arq
    RetVal = Shell("NOTEPAD.EXE " + Arq, vbMaximizedFocus)
End Sub
Private Function Sugestao(CnpjCpf As String, FisJur As String) As String
    Sugestao = ""
    If Len(CnpjCpf) > 0 Then
        If Len(RTrim(CnpjCpf)) < 11 Then
           Exit Function
        End If
        CgcCpo = ""
        For A = 1 To Len(CnpjCpf)
            If Mid(CnpjCpf, A, 1) >= "0" And Mid(CnpjCpf, A, 1) <= "9" Then
                CgcCpo = CgcCpo + Mid(CnpjCpf, A, 1)
            End If
        Next A
        If FisJur = "F" Then
            CgcCpo = Right("000000000000" + CgcCpo, 11)
            CnpjCpf = Mid(CgcCpo, 1, 3) + "." + Mid(CgcCpo, 4, 3) + "." + Mid(CgcCpo, 7, 3) + "-" + Mid(CgcCpo, 10, 2)
        Else
            CgcCpo = Right("0000000000000000" + CgcCpo, 14)
            CnpjCpf = Mid(CgcCpo, 1, 2) + "." + Mid(CgcCpo, 3, 3) + "." + Mid(CgcCpo, 6, 3) + "/" + Mid(CgcCpo, 9, 4) + "-" + Mid(CgcCpo, 13, 2)
        End If
        GetCgcCpf = MNull(CnpjCpf)
        If Mid(MNull(CnpjCpf), 3, 1) = "." Or Mid(MNull(CnpjCpf), 4, 1) = "." Then
            MsgInvCgcCpf = True
            CnpjInvalidoMens = True
            ValidarCgcCpf
        Else
            InvCgcCpf = True
        End If
   
        Sugestao = Left(CnpjCpf, Len(CnpjCpf) - 2) + DacCgc
    End If
End Function
Private Sub CmdCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    ServerOk = ""
End Sub
