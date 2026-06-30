Attribute VB_Name = "ModuloGeral"
Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hwnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long
Public Declare Sub mouse_event Lib "user32" (ByVal dwFlags As Long, ByVal dx As Long, ByVal dy As Long, ByVal cButtons As Long, ByVal dwExtraInfo As Long)
'***********************************************
Global UserName As String
Global UserMachine As String
Global EmUso As Boolean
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
    '*****************************************************************************************************************************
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
        Print #1, "DEL Livro.Exe"
        Print #1, "COPY F:\Integrado\" + CaminhoOracle + "\Livro.Exe C:\Integrado\" + CaminhoOracle + "\Livro.Exe"
        Close #1
        RetVal = Shell("C:\Linner\Sto.Bat", vbHide)
    End If
    '*****************************************************************************************************************************
    CaminhoSistema = "F:\Integrado\" + CaminhoOracle + "\Livro"
    '*****************************************************************************************************************************
    If UsuarioBanco = "ORACLE" Then
        CaminhoRelatorio = "F:\Integrado\" + CaminhoOracle + "\Rpt\"
    End If
    '*****************************************************************************************************************************
    If UsuarioBanco = "PG" Then
        CaminhoRelatorio = "F:\Integrado\" + CaminhoOracle + "\Rpt_Pg\"
    End If
    '*****************************************************************************************************************************
    AspTip = "'"
    '*****************************************************************************************************************************
    On Error GoTo Erros
    '*****************************************************************************************************************************
    If UsuarioBanco = "ORACLE" Then
        ServicoOracle = ConexaoOracle
        UsuarioOracle = UsuarioConexao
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
        '*************************************************************************************************************************
        UsuarioOracle = UCase("linner")
        '*************************************************************************************************************************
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
    MDIForm1.StatusBar1.Panels(3) = CStr(MNull(TblWorkEmp("Empresa"))) + " - " + TblWorkEmp("Fantasia") + " - " + CStr(TblWorkEmp("Data"))
    MDIForm1.LblData = CStr(Format(TblWorkEmp("Data"), "DD/MM/YY"))
    '*****************************************************************************************************************************
    '********************************************* LIVENTRADATMP *****************************************************************
    '*****************************************************************************************************************************
    TabelaTmp = "LivEntradaTmp"
    IndiceTmp = "Especie, Cfop, TipoMovimento, Fornecedor"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '*****************************************************************************************************************************
    '********************************************* LIVSAIDATMP *******************************************************************
    '*****************************************************************************************************************************
    TabelaTmp = "LivSaidaTmp"
    IndiceTmp = "Especie, Cfop, TipoMovimento"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '*****************************************************************************************************************************
    '********************************************* LIVECFSALDOTMP ****************************************************************
    '*****************************************************************************************************************************
    TabelaTmp = "LivEcfSaldoTmp"
    IndiceTmp = "Empresa, Ecf, Data"
    If CriaTabelaGlobal(TabelaTmp, IndiceTmp) = False Then
        MsgBox "Tabela não criada.", vbCritical, TabelaTmp
        End
    End If
    '*****************************************************************************************************************************
    SQL = " SELECT LogContabil,LogLivro FROM CadEmpresaIntegracao"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    LogContabil = MNull(TblCons("LogContabil")) = "X"
    LogLivro = MNull(TblCons("LogLivro")) = "X"
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    MDIForm1.Show
    '*****************************************************************************************************************************
    Exit Sub
Erros:
    If Left(Err.Description, 9) = "ORA-01017" Then
        MsgBox "Usuário Inválido/Senha Inválida", vbCritical, "Atenção!"
        RetVal = Shell("C:\Integrado\" + CaminhoOracle + "\Livro.Exe ", vbNormalFocus)
        Screen.MousePointer = 0
        End
        Exit Sub
    End If
    If Left(Err.Description, 9) = "ORA-12154" Then
        MsgBox "Não foi possível resolver nome de serviço", vbCritical, "Atenção!"
        RetVal = Shell("C:\Integrado\" + CaminhoOracle + "\Livro.Exe ", vbNormalFocus)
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
'****************************************************************************************************************************
Private Sub CriaUsuario()
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, "CREATE USER SUPERVISOR IDENTIFIED BY 123456 DEFAULT TABLESPACE DADOS TEMPORARY TABLESPACE TEMP ACCOUNT UNLOCK;"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************


    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, "GRANT CONNECT TO SUPERVISOR WITH ADMIN OPTION;"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************


    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, "GRANT DBA TO SUPERVISOR WITH ADMIN OPTION" + ";"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************

    SQL = "SELECT ROLE FROM ROLE_TAB_PRIVS WHERE ROLE = 'ROL_LINNER' AND  ROWNUM = 1"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If Not (TblCons.EOF) Then
        '************************************************************************************************************************
        Arq = "C:\Linner\CRIAUSER.SQL"
        Open Arq For Output As #1
        Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
        Print #1, "GRANT ROL_LINNER TO SUPERVISOR;"
        Print #1, "EXIT;"
        Close
        '************************************************************************************************************************
        Arq = "C:\Linner\CRIAUSER.BAT"
        Open Arq For Output As #1
        Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
        Print #1, "EXIT"
        Close
        '************************************************************************************************************************
        Call MShell(Arq, False)
        '************************************************************************************************************************

        '************************************************************************************************************************
        Arq = "C:\Linner\CRIAUSER.SQL"
        Open Arq For Output As #1
        Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
        Print #1, "ALTER USER SUPERVISOR DEFAULT ROLE ROL_LINNER" + ";"
        Print #1, "EXIT;"
        Close
        '************************************************************************************************************************
        Arq = "C:\Linner\CRIAUSER.BAT"
        Open Arq For Output As #1
        Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
        Print #1, "EXIT"
        Close
        '************************************************************************************************************************
        Call MShell(Arq, False)
        '************************************************************************************************************************

    End If
    Set TblCons = Nothing




    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, "GRANT EXECUTE ANY PROCEDURE TO SUPERVISOR;"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************

    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, "GRANT SELECT ANY TABLE TO SUPERVISOR;"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************

    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, "GRANT INSERT ANY TABLE TO SUPERVISOR;"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************

    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, "GRANT UPDATE ANY TABLE TO SUPERVISOR;"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************

    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, "GRANT DELETE ANY TABLE TO SUPERVISOR;"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************

    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, "GRANT ALTER ANY TABLE TO SUPERVISOR;"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************

    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, "GRANT CREATE ANY INDEX TO SUPERVISOR;"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************

    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, "GRANT DROP ANY TABLE TO SUPERVISOR;"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************

    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, "GRANT CREATE ANY TABLE TO SUPERVISOR;"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************

    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, "GRANT DBA TO SUPERVISOR;"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************

    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, "GRANT CREATE ANY TRIGGER TO SUPERVISOR;"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************

    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, "GRANT CREATE SESSION TO SUPERVISOR;"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************

    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, "GRANT CREATE USER TO SUPERVISOR;"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************

    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, "GRANT UNLIMITED TABLESPACE TO SUPERVISOR;"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************

    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, "GRANT SELECT ANY SEQUENCE TO SUPERVISOR;"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************

    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, "GRANT CREATE SEQUENCE TO SUPERVISOR;"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************

    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, "GRANT ALTER ANY SEQUENCE TO SUPERVISOR;"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************

    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, "GRANT DROP ANY SEQUENCE TO SUPERVISOR;"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************

    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, "GRANT SELECT ANY SEQUENCE TO SUPERVISOR;"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************

    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, "GRANT SELECT ON V_$SESSION TO SUPERVISOR;"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************

    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, "GRANT SELECT ON DBA_TAB_PRIVS TO SUPERVISOR;"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************

    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, "GRANT SELECT ON DBA_SYNONYMS TO SUPERVISOR;"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************

    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, "GRANT CREATE PUBLIC SYNONYM TO SUPERVISOR;"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************
    Kill "C:\Linner\CRIAUSER.SQL"
    Kill "C:\Linner\CRIAUSER.BAT"
    '************************************************************************************************************************
End Sub
Private Sub DuplicarLinnerSupervisor()
    SQL = " SELECT Usuario FROM MnuUsuario WHERE Usuario = " + MSqlStr("SUPERVISOR")
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons.EOF Then
       SQL = "INSERT INTO MnuUsuario(Usuario, Nome, Lider, Suplente)  VALUES( 'SUPERVISOR', 'LINNER', 'LINNER', 'LINNER')"
       AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '************************************************************************************************************************
    SQL = " SELECT COUNT(*)" + Chr(13)
    SQL = SQL + " FROM (" + Chr(13)
    SQL = SQL + "       SELECT Programa,Botao,BotaoAcesso,PastaAcesso FROM MnuVinculo WHERE Usuario =" + MSqlStr("LINNER") + Chr(13)
    SQL = SQL + "       MINUS" + Chr(13)
    SQL = SQL + "       SELECT Programa,Botao,BotaoAcesso,PastaAcesso FROM MnuVinculo WHERE Usuario =" + MSqlStr("SUPERVISOR") + Chr(13)
    SQL = SQL + "      )" + Chr(13)
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons(0) <> 0 Then
        SQL = "DELETE MnuVinculo WHERE Usuario =" + MSqlStr("SUPERVISOR")
        AbreTabela.SqlSELECT (SQL)
        SQL = "INSERT INTO MnuVinculo "
        SQL = SQL + " SELECT Programa,Botao," + MSqlStr("SUPERVISOR") + ",BotaoAcesso,PastaAcesso "
        SQL = SQL + " FROM MnuVinculo  WHERE Usuario =" + MSqlStr("LINNER")
        AbreTabela.SqlSELECT (SQL)
    End If
    Set TblCons = Nothing
    '************************************************************************************************************************
End Sub
'****************************************************************************************************************************
Sub SQLExecutar(ByVal SQLIns As String)
    '****************************************************************************************************************************
    With Comando
        .ActiveConnection = Arquivo
        .CommandText = SQLIns
        .CommandType = adCmdText
    End With
End Sub

Public Function CriaObjeto(ByVal SqlCriacao As String)
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.SQL"
    Open Arq For Output As #1
    Print #1, "CONN LINNER/LINCNX@" + ServicoOracle + ";"
    Print #1, SqlCriacao + ";"
    Print #1, "EXIT;"
    Close
    '************************************************************************************************************************
    Arq = "C:\Linner\CRIAUSER.BAT"
    Open Arq For Output As #1
    Print #1, "SQLPLUS.EXE /NOLOG @C:\Linner\CRIAUSER.SQL"
    Print #1, "EXIT"
    Close
    '************************************************************************************************************************
    Call MShell(Arq, False)
    '************************************************************************************************************************
End Function





