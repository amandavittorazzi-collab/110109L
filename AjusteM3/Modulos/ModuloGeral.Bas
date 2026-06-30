Attribute VB_Name = "ModuloGeral"
Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hwnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long
Public Declare Sub mouse_event Lib "user32" (ByVal dwFlags As Long, ByVal dx As Long, ByVal dy As Long, ByVal cButtons As Long, ByVal dwExtraInfo As Long)
'*********************************************************************************************************************************

Global UsuarioLinner As String
Global UsuarioSenha As String
'***********************************************
'***********************************************
Sub Main()
    '*****************************************************************************************************************************
    FuncoesPlSqlBibl000.PropCaminhoCliente = CaminhoCliente
    FuncoesPlSqlBibl000.PropCaminhoOracle = CaminhoOracle
    FuncoesPlSqlBibl000.PropSenhaOracle = SenhaOracle
    FuncoesPlSqlBibl000.PropServicoOracle = ServicoOracle
    FuncoesPlSqlBibl000.PropUsuarioOracle = UsuarioOracle
    '*****************************************************************************************************************************
    Screen.MousePointer = 11
    '****************************************************************************************************************************
    Open PastaLinner + "SEN" For Input As #1
    Line Input #1, UsuarioLinner
    Line Input #1, UsuarioSenha
    Close #1
    '****************************************************************************************************************************
    Desenvolvimento = False
    If ArquivExiste("D:\Programas_VB\Integrado\Geral\Menu\Menu.vbp") Then
        Desenvolvimento = True
    End If
    '****************************************************************************************************************************
    If Left(App.Path, 3) = "F:\" Then
        Open "C:\Linner\Sto.Bat" For Output As #1
        Print #1, "C:"
        Print #1, "CD\"
        Print #1, "MD Integrado"
        Print #1, "CD Integrado"
        Print #1, "MD " + CaminhoOracle
        Print #1, "CD " + CaminhoOracle
        Print #1, "DEL AjustaM3.Exe"
        Print #1, "COPY F:\Integrado\" + CaminhoOracle + "\AjustaM3.Exe C:\Integrado\" + CaminhoOracle + "\AjustaM3.Exe"
        Close #1
        RetVal = Shell("C:\Linner\Sto.Bat", vbHide)
    End If
    '*****************************************************************************************************************************
    CaminhoSistema = "F:\Integrado\" + CaminhoOracle + "\AjustaM3"
    '*****************************************************************************************************************************
    If UsuarioBanco = "ORACLE" Then
        CaminhoRelatorio = "F:\Integrado\" + CaminhoOracle + "\Rpt\"
    End If
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then
        CaminhoRelatorio = "F:\Integrado\" + CaminhoOracle + "\T" + UsuarioCodigo + "_Pg\"
    End If
    '*****************************************************************************************************************************
    AspTip = "'"
    '*****************************************************************************************************************************
    On Error GoTo Erros
    '*****************************************************************************************************************************
    If UsuarioBanco = "ORACLE" Then
        If UsuarioConexao = "ORACLE" Then
            UsuarioOracle = "LINNER"
        Else
            UsuarioOracle = UsuarioConexao
        End If
        SenhaOracle = "LINCNX"
        '*************************************************************************************************************************
        Conn = "Provider=OraOLEDB.Oracle.1;Password=" + SenhaOracle + ";Persist Security Info=True;User ID=" + UsuarioOracle + ";Data Source=" + ServicoOracle
        Set Arquivo = New Connection
        With Arquivo
            .ConnectionString = Conn
            .CursorLocation = adUseServer
            .Open
        End With
        '*************************************************************************************************************************
        Set Comando = New Command
    End If
    '*****************************************************************************************************************************
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then
        '*************************************************************************************************************************
        UsuarioOracle = "linner"
        SenhaOracle = "LINCNX"
        IpServidor = UsuarioConexao
        BaseDados = UsuarioBaseDados
        '*************************************************************************************************************************
        Set Conn = New ADODB.Connection
        Conn.ConnectionString = "DRIVER={PostgreSQL ODBC Driver(UNICODE)};SERVER=" + IpServidor + ";DATABASE=" + BaseDados + ";UID=" + UsuarioOracle + ";PWD=" + SenhaOracle
        Conn.ConnectionTimeout = 10
        Conn.CommandTimeout = 50000
        Set Arquivo = New Connection
        With Arquivo
        .ConnectionString = Conn
        .CursorLocation = adUseServer
        .ConnectionTimeout = 10
        .CommandTimeout = 50000
        .Open
        End With
        '*************************************************************************************************************************
    End If
    '*****************************************************************************************************************************
    Set AbreTabela = New ClasseAcesso
    '*****************************************************************************************************************************
    '********************************************* BINARY ************************************************************************
    '*****************************************************************************************************************************
    If UsuarioBanco = "ORACLE" Then
        SQL = "ALTER SESSION SET NLS_SORT = 'BINARY'"
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
    '********************************************* ACESSA USUARIO SISTEMA ********************************************************
    '*****************************************************************************************************************************
    SQL = " SELECT Codigo FROM MnuUsuario WHERE Usuario = " + MSqlStr(UsuarioLinner) + " AND Senha = " + MSqlStr(UsuarioSenha)
    Set TblWorkUsu = AbreTabela.SqlSELECT(SQL)
    If TblWorkUsu.EOF Then
        MsgBox "Usuário não Cadastrado" + Chr(13) + "ou Senha Inválida ,,,", vbCritical, "Atenção !!!"
        Set TblWorkUsu = Nothing
        End
    Else
        UsuarioCodigo = TblWorkUsu("Codigo")
    End If
    Set TblWorkUsu = Nothing
    '*****************************************************************************************************************************
    '*****************************************************************************************************************************
    '*****************************************************************************************************************************
    ErrSql = True
    If TabelaExiste("T" + UsuarioCodigo + "_WorkEmp") = False Then
       SQL = " CREATE TABLE T" + UsuarioCodigo + "_WorkEmp AS SELECT * FROM WORKEMP"
       AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
    '*****************************************************************************************************************************
    '*****************************************************************************************************************************
    SQL = " SELECT * FROM T" + UsuarioCodigo + "_WorkEmp"
    Set TblWorkEmp = AbreTabela.SqlSELECT(SQL)
    '*****************************************************************************************************************************
    SQL = " SELECT * FROM CadEmpresa WHERE Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblEmpresa = AbreTabela.SqlSELECT(SQL)
    Set TblCadEmpresa = AbreTabela.SqlSELECT(SQL)
    '*****************************************************************************************************************************
    SQL = "DROP TABLE T" + UsuarioCodigo + "_WorkEmpRel"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " CREATE TABLE T" + UsuarioCodigo + "_WorkEmpRel" + " (" + Chr(13)
    SQL = SQL + "Empresa    Varchar2(2)    NULL," + Chr(13)
    SQL = SQL + "Data       DATE           NULL," + Chr(13)
    SQL = SQL + "Fantasia   Varchar2(20)   NULL," + Chr(13)
    SQL = SQL + "Nome       Varchar2(50)   NULL," + Chr(13)
    SQL = SQL + "Observacao Varchar2(1024) NULL," + Chr(13)
    SQL = SQL + "Flag       Varchar2(10)   NULL" + Chr(13)
    SQL = SQL + ")  NOLOGGING" + Chr(13)
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    SQL = " INSERT INTO T" + UsuarioCodigo + "_WorkEmpRel" + Chr(13)
    SQL = SQL + " SELECT " + Chr(13)
    SQL = SQL + " Codigo" + " ," + Chr(13)
    SQL = SQL + MSqlDat(TblWorkEmp("Data")) + " ," + Chr(13)
    SQL = SQL + " Fantasia" + " ," + Chr(13)
    SQL = SQL + " Nome" + " ," + Chr(13)
    SQL = SQL + "NULL" + " ," + Chr(13)
    SQL = SQL + "NULL" + "  " + Chr(13)
    SQL = SQL + " FROM CadEmpresa"
    AbreTabela.SqlSELECT (SQL)
    '*****************************************************************************************************************************
    IntegracaoTerceiros = True
    '*****************************************************************************************************************************
    '*****************************************************************************************************************************
    FrmAjustaM3.Show
    '*****************************************************************************************************************************
    Exit Sub
Erros:
    If Left(Err.Description, 9) = "ORA-01017" Then
        MsgBox "Usuário Inválido/Senha Inválida", vbCritical, "Atenção!"
        RetVal = Shell("C:\Integrado\" + CaminhoOracle + "\AjustaM3.Exe ", vbNormalFocus)
        Screen.MousePointer = 0
        End
        Exit Sub
    End If
    If Left(Err.Description, 9) = "ORA-12154" Then
        MsgBox "Não foi possível resolver nome de serviço", vbCritical, "Atenção!"
        RetVal = Shell("C:\Integrado\" + CaminhoOracle + "\AjustaM3.Exe ", vbNormalFocus)
        Screen.MousePointer = 0
        End
        Exit Sub
    End If
    MsgBox "Erro: " + CStr(Err.Number) + Chr(13) + "Descrição: " + Err.Description, vbCritical, "Atenção!"
    End
    Exit Sub
End Sub
Sub PgLinner()
    Dim iRet As Long
    iRet = ShellExecute(MDIForm1.hwnd, vbNullString, "http://www.linner.com.br", _
    vbNullString, "c:\", -1)
End Sub
Sub SQLExecutar(ByVal SQLIns As String)
    With Comando
        .ActiveConnection = Arquivo
        .CommandText = SQLIns
        .CommandType = adCmdText
    End With
End Sub
Sub SQLExecutarMdb(ByVal SQLIns As String)
    With Comando
        .ActiveConnection = ArquivoMdb
        .CommandText = SQLIns
        .CommandType = adCmdText
    End With
End Sub

Public Function AtivarMdi()
    Dim Titulo As String
    On Error Resume Next
    '----------------------------------------------------------------
    SistemaUso = UCase(MLeft(FrmSenha.Caption + " ", " "))
    If TblWorkEmp.EOF Then
        SQL = " INSERT INTO WorkEmp(Empresa,Data,Fantasia)"
        SQL = SQL + " VALUES ("
        SQL = SQL + MSqlStr("01") + ", "
        SQL = SQL + " TO_DATE ( '01/01/2002', 'DD/MM/RRRR') " + ", "
        SQL = SQL + MSqlStr("LINNER") + ") "
        AbreTabela.SqlSELECT (SQL)
    End If
    '****************************************************************************************************************
    SQL = " SELECT * FROM WorkEmp"
    Set TblWorkEmp = AbreTabela.SqlSELECT(SQL)
     '***************************************************************************************************************
    If TabelaExiste("VI_SL_SUPERUS") Then
       IntegracaoTerceiros = True
    End If
     '****************************************************************************************************************
    If TabelaExiste("VI_DBLINK") Then
       Link = "@LinnerSuperus"
    Else
       Link = ""
    End If
     '***************************************************************************************************************
    MDIForm1.LblData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YY")
    MDIForm1.StatusBar1.Panels(3) = CStr(TblWorkEmp("Empresa")) + " - " + TblWorkEmp("Fantasia") + " - " + CStr(TblWorkEmp("Data"))
     '***************************************************************************************************************
     '***************************************************************************************************************
     '***************************************************************************************************************
    If ArquivExiste("F:\Integrado\Servico\LogoOra.jpg") Then
        MDIForm1.Picture = LoadPicture("F:\Integrado\Servico\LogoOra.jpg")
    End If
     '***************************************************************************************************************
    SQL = " SELECT * FROM LivCadEmpresa WHERE Codigo  = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsTipoEmpresa = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsTipoEmpresa.EOF) Then
      TipoEmpresa = TblConsTipoEmpresa("Tipo")
    End If
    Set TblConsTipoEmpresa = Nothing
     '***************************************************************************************************************
    SQL = " SELECT E.Tipo AS Tipo,C.UF AS UF FROM CadEmpresa E,Cep C WHERE E.Cep = C.Codigo AND   E.Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    SQLExecutar SQL
    Set TblCons = Comando.Execute
    If TblCons("Tipo") = "I" Then TipoOracle = "INDUSTRIA"
    If TblCons("Tipo") = "C" Then TipoOracle = "COMERCIO"
    If TblCons("Tipo") = "V" Then TipoOracle = "VAREJO"
    If TblCons("Tipo") = "T" Then TipoOracle = "TRANSFORMACAO"
    EmpresaUF = TblCons("UF")
    Set TblCons = Nothing
     '***************************************************************************************************************
    ArqC = UCase("C:\Integrado\" + CaminhoOracle + "\" + MChrDos(App.EXEName, False) + "\" + MChrDos(App.EXEName, False) + ".Exe")
    Titulo = " " + MVersao(App.Major, App.Minor, App.Revision) + " [" + UsuarioOracle + "@" + ServicoOracle + "/" + CaminhoOracle + "-" + TipoOracle + "] ["
    '***************************************************************************************************************
    VersionPro = " 7.01.19 "
    '***************************************************************************************************************
    SQL = " SELECT SUBSTR(VersaoBanco,1,7) AS Versao FROM Instalacao"
    Set TblConsVersao = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsVersao.EOF) Then
      If TblConsVersao("Versao") <> Trim(VersionPro) Then
         MsgBox "Versão do Executável" + Chr(13) + "      " + VersionPro + Chr(13) + Chr(13) + Chr(13) + "  Versão do Banco" + Chr(13) + "       " + TblConsVersao("Versao") + Chr(13) + Chr(13) + Chr(13) + "USO NÃO AUTORIZADO !!!", vbCritical, "ATENÇÃO !!!"
         Set TblConsVersao = Nothing
         End
      End If
    End If
    Set TblConsVersao = Nothing
     '***************************************************************************************************************
    MDIForm1.Caption = FrmSenha.Caption + VersionPro + MMsn(Titulo, 3) + "]"
2000
    On Error GoTo 0
    MDIForm1.Show: DoEvents
    '******************************************************************************************
    If Val(Right(ServicoLoja, 2)) = 0 Then
       ServicoLoja = ServicoLoja + TblWorkEmp("Empresa")
    End If
    '******************************************************************************************
    SQL = " SELECT  TRIM(UPPER(Machine))"
    SQL = SQL + " FROM "
    SQL = SQL + " v$session "
    SQL = SQL + " WHERE "
    SQL = SQL + " AudSid=UserEnv('Sessionid')"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    MaquinaConect = ""
    MAQUINA = MNull(TblCons(0))
    For A = 1 To Len(MAQUINA)
        If Mid(MAQUINA, A, 1) >= " " And Mid(MAQUINA, A, 1) < "z" Then
            MaquinaConect = MaquinaConect + Mid(MAQUINA, A, 1)
        End If
    Next A
    UsuarioMachine = MaquinaConect
    Set TblCons = Nothing
    '******************************************************************************************
    Matriz_Filial = MatrizFilial
    '******************************************************************************************
    MDIForm1.CmdWorkEmp.SetFocus
    '******************************************************************************************
    ProdutoFormacao
    If TabelaExiste("VI_SL_SUPERUS") Then
       SuperusIntegracao = True
    End If
End Function
