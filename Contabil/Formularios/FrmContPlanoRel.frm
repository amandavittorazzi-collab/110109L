VERSION 5.00
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmContPlanoRel 
   Caption         =   "Cadastro de Plano de Contas"
   ClientHeight    =   6375
   ClientLeft      =   60
   ClientTop       =   450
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
   Icon            =   "FrmContPlanoRel.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   6375
   ScaleWidth      =   11475
   Begin VB.Frame Frame1 
      Height          =   6345
      Left            =   0
      TabIndex        =   0
      Top             =   30
      Width           =   11475
      Begin VB.CheckBox ChkSalto 
         Caption         =   "Não Saltar página entre quebras de Grupos"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   3090
         TabIndex        =   4
         Top             =   3810
         Width           =   5385
      End
      Begin VB.CommandButton CmdImpOK 
         Caption         =   "&Imprimir"
         Height          =   1000
         Left            =   570
         Picture         =   "FrmContPlanoRel.frx":08CA
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   5000
         Width           =   5000
      End
      Begin VB.CommandButton CmdImpCancel 
         Caption         =   "&Sair"
         Height          =   1000
         Left            =   5880
         Picture         =   "FrmContPlanoRel.frx":0BD4
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   5000
         Width           =   5000
      End
      Begin Crystal.CrystalReport Imprimir 
         Left            =   30
         Top             =   5850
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
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Relatório do Plano de Contas"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   36
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   840
         Left            =   690
         TabIndex        =   1
         Top             =   600
         Width           =   10005
      End
   End
End
Attribute VB_Name = "FrmContPlanoRel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
    ServerOk = "OK"
    Me.Height = 6885
    Me.Width = 11595
    Move (MDIForm1.Width - Width) / 2 - 100, (MDIForm1.Height - Height) / 2 - 950
    '****************************************************************************************************************************
    Me.Show
    DoEvents
    '****************************************************************************************************************************
    CmdImpOk.SetFocus
End Sub
Private Sub CmdImpOk_Click()
    Nivel = "N"
    Me.Hide
    Msg = MsgBox("Deseja gerar apenas Contas Sintéticas ???", vbExclamation + vbYesNo + vbDefaultButton2, "Atenção!")
    If Msg = vbYes Then
        QuatroGrau = "S"
    Else
        QuatroGrau = "N"
    End If
    If QuatroGrau = "N" Then
        Msg = MsgBox("Imprimir Todos os Niveis de Contas ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção!")
        If Msg = vbNo Then
            Nivel = "S"
        End If
    End If
    '****************************************************************************************************************************
    If QuatroGrau = "N" Then
        Referenciais = "N"
        If ChkSalto.Value = 0 Then
            Msg = MsgBox("Imprimir Contas Referenciais ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção!")
            If Msg = vbYes Then
                Referenciais = "S"
            End If
        End If
        Msg = MsgBox("Contas Analiticas em ordem Alfabética ???", vbExclamation + vbYesNo + vbDefaultButton1, "Atenção!")
        Alfabetica = "N"
        If Msg = vbYes Then
            Alfabetica = "S"
        End If
    End If
    '****************************************************************************************************************************
    Me.Show: DoEvents
    '****************************************************************************************************************************
    SQL = "DROP TABLE " + "T" + UsuarioCodigo + "_ContPlanoRel"
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    SQL = " CREATE TABLE " + "T" + UsuarioCodigo + "_ContPlanoRel" + Chr(13)
    SQL = SQL + " AS " + Chr(13)
    SQL = SQL + " SELECT * FROM ContPlano " + Chr(13)
    SQL = SQL + " WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + " AND   Padrao  IN ('00'," + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
    If QuatroGrau = "S" Then
        SQL = SQL + " AND Elementar = " + MSqlStr("B") + Chr(13)
    End If
    If Nivel = "S" Then
        SQL = SQL + " AND Nivel < " + MSqlStr("900") + Chr(13)
    End If
    '****************************************************************************************************************************
    AbreTabela.SqlSELECT (SQL)
    '****************************************************************************************************************************
    Screen.MousePointer = vbHourglass
    '****************************************************************************************************************************
    Me.Caption = "Gerando Relatorio...": DoEvents
    '****************************************************************************************************************************
    If UsuarioBanco = "PG" Then Imprimir.Connect = Conn Else Imprimir.Connect = ";UID=" + UsuarioOracle + ";pwd=" + SenhaOracle + ";DSN=" + ServicoOracle
    '****************************************************************************************************************************
    Imprimir.WindowTitle = Me.Caption
    '****************************************************************************************************************************
    If QuatroGrau = "S" Then
        If ChkSalto.Value = 0 Then
            Rpt = "ContPlanoBasica.Rpt"
        Else
            Rpt = "ContPlanoBasicaII.Rpt"
        End If
    Else
        If ChkSalto.Value = 0 Then
            If Referenciais = "N" Then
                If Alfabetica = "S" Then
                    Rpt = "ContPlano.Rpt"
                Else
                    Rpt = "ContPlanoNum.Rpt"
                End If
            Else
                If Alfabetica = "S" Then
                    Rpt = "ContPlanoRef.Rpt"
                Else
                    Rpt = "ContPlanoRefNum.Rpt"
                End If
            End If
        Else
            Rpt = "ContPlanoII.Rpt"
        End If
    End If
    '****************************************************************************************************************************
    Imprimir.ReportFileName = CaminhoRelatorio + Rpt
    '****************************************************************************************************************************
    If Not (ArquivExiste(Imprimir.ReportFileName)) Then Screen.MousePointer = 0: Me.Hide: MsgBox "NÃO EXISTE O RELATÓRIO" + Chr(13) + Chr(13) + UCase(Imprimir.ReportFileName), vbExclamation, "Atenção !!!": Me.Show: Exit Sub
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContPlanoBasica.rpt") Then
        '************************************************************************************************************************
        Sql_ContPlanoBasica
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContPlanoBasicaII.rpt") Then
        '************************************************************************************************************************
        Sql_ContPlanoBasicaII
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContPlano.rpt") Then
        '************************************************************************************************************************
        Sql_ContPlano
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContPlanoNum.rpt") Then
        '************************************************************************************************************************
        Sql_ContPlanoNum
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContPlanoRef.rpt") Then
        '************************************************************************************************************************
        Sql_ContPlanoRef
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContPlanoRefNum.rpt") Then
        '************************************************************************************************************************
        Sql_ContPlanoRefNum
        '************************************************************************************************************************
        Imprimir.SQLQuery = SQL
    End If
    '****************************************************************************************************************************
    If UCase(Rpt) = UCase("ContPlanoII.rpt") Then
        '************************************************************************************************************************
        Sql_ContPlanoII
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
Private Sub Sql_ContPlanoBasica()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     ContPlanoRel.Redutor," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Classificacao," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Descricao," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Elementar," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Nivel," + Chr(13)
    SQL = SQL + "     ContPlanoRel.UMovimento," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Grupo," + Chr(13)
    SQL = SQL + "     ContPlanoRel.GrupoGeral," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContPlanoRel ContPlanoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE ContPlanoRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   ContPlanoRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   ContPlanoRel.Redutor<>'00000-0'" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContPlanoRel.GrupoGeral ASC," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Grupo ASC," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Classificacao ASC" + Chr(13)
End Sub
Private Sub Sql_ContPlanoBasicaII()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     ContPlanoRel.Redutor," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Classificacao," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Descricao," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Elementar," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Nivel," + Chr(13)
    SQL = SQL + "     ContPlanoRel.UMovimento," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Grupo," + Chr(13)
    SQL = SQL + "     ContPlanoRel.GrupoGeral," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContPlanoRel ContPlanoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE ContPlanoRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   ContPlanoRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   ContPlanoRel.Redutor<>'00000-0'" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContPlanoRel.GrupoGeral ASC," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Grupo ASC," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Classificacao ASC" + Chr(13)
End Sub
Private Sub Sql_ContPlanoNum()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     ContPlanoRel.Redutor," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Classificacao," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Descricao," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Elementar," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Nivel," + Chr(13)
    SQL = SQL + "     ContPlanoRel.UMovimento," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Grupo," + Chr(13)
    SQL = SQL + "     ContPlanoRel.GrupoGeral," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContPlanoRel ContPlanoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE ContPlanoRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   ContPlanoRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   ContPlanoRel.Redutor<>'00000-0'" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContPlanoRel.GrupoGeral ASC," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Grupo ASC," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Elementar ASC," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Classificacao ASC" + Chr(13)
End Sub
Private Sub Sql_ContPlanoII()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     ContPlanoRel.Redutor," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Classificacao," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Descricao," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Elementar," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Nivel," + Chr(13)
    SQL = SQL + "     ContPlanoRel.UMovimento," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Grupo," + Chr(13)
    SQL = SQL + "     ContPlanoRel.GrupoGeral," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContPlanoRel ContPlanoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE ContPlanoRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   ContPlanoRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   ContPlanoRel.Redutor<>'00000-0'" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContPlanoRel.GrupoGeral ASC," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Grupo ASC," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Elementar ASC," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Descricao ASC" + Chr(13)
End Sub
Private Sub Sql_ContPlano()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     ContPlanoRel.Redutor," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Classificacao," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Descricao," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Elementar," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Nivel," + Chr(13)
    SQL = SQL + "     ContPlanoRel.UMovimento," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Grupo," + Chr(13)
    SQL = SQL + "     ContPlanoRel.GrupoGeral," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContPlanoRel ContPlanoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE ContPlanoRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   ContPlanoRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   ContPlanoRel.Redutor<>'00000-0'" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContPlanoRel.GrupoGeral ASC," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Grupo ASC," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Elementar ASC," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Descricao ASC" + Chr(13)
End Sub
Private Sub Sql_ContPlanoRef()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     ContPlanoRel.Redutor," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Classificacao," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Descricao," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Elementar," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Nivel," + Chr(13)
    SQL = SQL + "     ContPlanoRel.UMovimento," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Grupo," + Chr(13)
    SQL = SQL + "     ContPlanoRel.GrupoGeral," + Chr(13)
    SQL = SQL + "     ContPlanoRel.SpedEcf," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContPlanoRel ContPlanoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "       " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE ContPlanoRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   ContPlanoRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   ContPlanoRel.Classificacao<>'00000000000'" + Chr(13)
    SQL = SQL + " AND   ContPlanoRel.Redutor<>'00000-0'" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContPlanoRel.GrupoGeral ASC," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Grupo ASC," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Elementar ASC," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Descricao ASC" + Chr(13)
End Sub
Private Sub Sql_ContPlanoRefNum()
    SQL = " SELECT" + Chr(13)
    SQL = SQL + "     ContPlanoRel.Redutor," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Classificacao," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Descricao," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Elementar," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Nivel," + Chr(13)
    SQL = SQL + "     ContPlanoRel.UMovimento," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Grupo," + Chr(13)
    SQL = SQL + "     ContPlanoRel.GrupoGeral," + Chr(13)
    SQL = SQL + "     ContPlanoRel.SpedEcf," + Chr(13)
    SQL = SQL + "     WorkEmpRel.Data," + Chr(13)
    SQL = SQL + "     CadEmpresa.Codigo," + Chr(13)
    SQL = SQL + "     CadEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CadEmpresa.Endereco," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cep," + Chr(13)
    SQL = SQL + "     CadEmpresa.Cnpj," + Chr(13)
    SQL = SQL + "     CadEmpresa.Ie," + Chr(13)
    SQL = SQL + "     CadEmpresa.Bairro," + Chr(13)
    SQL = SQL + "     CadEmpresa.Numero," + Chr(13)
    SQL = SQL + "     CepEmpresa.Nome," + Chr(13)
    SQL = SQL + "     CepEmpresa.Uf" + Chr(13)
    SQL = SQL + " FROM " + UsuarioOracle + ".T" + UsuarioCodigo + "_ContPlanoRel ContPlanoRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".T" + UsuarioCodigo + "_WorkEmpRel WorkEmpRel," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".CadEmpresa CadEmpresa," + Chr(13)
    SQL = SQL + "      " + UsuarioOracle + ".Cep CepEmpresa" + Chr(13)
    SQL = SQL + " WHERE ContPlanoRel.Empresa = WorkEmpRel.Empresa" + Chr(13)
    SQL = SQL + " AND   ContPlanoRel.Empresa = CadEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   CadEmpresa.Cep = CepEmpresa.Codigo" + Chr(13)
    SQL = SQL + " AND   ContPlanoRel.Classificacao<>'00000000000'" + Chr(13)
    SQL = SQL + " AND   ContPlanoRel.Redutor<>'00000-0'" + Chr(13)
    SQL = SQL + " ORDER BY" + Chr(13)
    SQL = SQL + "     ContPlanoRel.GrupoGeral ASC," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Grupo ASC," + Chr(13)
    SQL = SQL + "     ContPlanoRel.Elementar ASC" + Chr(13)
End Sub
Private Sub CmdImpCancel_Click()
    Unload Me
End Sub
Private Sub Form_Unload(Cancel As Integer)
    FrmContPlano.Show
End Sub


