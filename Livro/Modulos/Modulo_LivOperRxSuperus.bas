Attribute VB_Name = "Modulo_LivOperRxSuperus"
Global BlqImp As Boolean
Global TipoModuloSuperus As String
Public Function Bloqueio_DadosCadastrais()
    Exit Function
    'Função de bloqueio para todos os usuário e todas as empresas quando a Importação dos Dados Cadastrais estiverem em uso.
    '***************************************************************************************************************************
    If Not TabelaExiste("CargaSuperusUso") Then
            Ms = ""
            Ms = "ATENÇÃO! - TABELA DE CONTROLE DE ATIVIDADES DO USUÁRIO NÃO EXISTE" + Chr(13)
       Ms = Ms + "FAVOR ENTRAR EM CONTATO COM SUPORTE (LINNER) PARA VERIFICAÇÃO..."
       MsgSair = MsgBox(Ms, vbExclamation, "ATENÇÃO !!!")
       Exit Function
    End If
    '***************************************************************************************************************************
    BlqImp = False
    On Error Resume Next
    TblConsCarga = Nothing
    SQL = "SELECT COUNT(*),Usuario FROM CargaSuperusUso GROUP BY Usuario"
    Set TblConsCarga = AbreTabela.SqlSELECT(SQL)
    If TblConsCarga.EOF Then
        SQL = "INSERT INTO CargaSuperusUso (Usuario,Empresa,Modulo) VALUES (" + MSqlStr(UsuarioOracle) + Chr(13)
        SQL = SQL + "," + MSqlStr(TblWorkEmp("Empresa")) + ", 'DADOSCADASTRAIS')"
        AbreTabela.SqlSELECT (SQL)
        BlqImp = False
    Else
        If TblConsCarga(0) <> 0 Then
            Ms = ""
            Set TblCons = Nothing
            SQL = "SELECT Username,Terminal,Program,Status FROM V_$session WHERE Program IN ('Livro.exe','vb6.exe')"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            MAQUINA = TblCons("Terminal")
            Set TblCons = Nothing
            SQL = "SELECT Usuario FROM CargaSuperusUso where Modulo = 'DADOSCADASTRAIS'"
            Set TblCons = AbreTabela.SqlSELECT(SQL)
            Usuario = TblCons("Usuario")
                 Ms = "O MÓDULO DE INTEGRAÇÃO ENTRE SUPERUS E LINNER ENCONTRA-SE" + Chr(13)
            Ms = Ms + "EM USO POR OUTRO USUÁRIO DO SISTEMA, É NECESSÁRIO AGUARDAR" + Chr(13)
            Ms = Ms + "O TERMINO DE SUAS OPERAÇÕES PARA QUE SEJA LIBERADA A IMPORTAÇÃO" + Chr(13)
            Ms = Ms + "PARA OUTRO USUÁRIO." + Chr(13) + Chr(13)
            Ms = Ms + "VERIFIQUE O USO DO SISTEMA PELO USUÁRIO (" + Usuario + ") NA MÁQUINA (" + MAQUINA + ")"
            MsgSair = MsgBox(Ms, vbExclamation, "ATENÇÃO !!!")
            Set TblCons = Nothing
            BlqImp = True
        Else
            SQL = "INSERT INTO CargaSuperusUso (Usuario,Empresa,Modulo) VALUES (" + MSqlStr(UsuarioOracle) + Chr(13)
            SQL = SQL + "," + MSqlStr(TblWorkEmp("Empresa")) + ", 'DADOSCADASTRAIS')"
            AbreTabela.SqlSELECT (SQL)
            BlqImp = False
        End If
    End If
End Function
Public Function Bloqueio_Modulo()
    'Função de bloqueio para todos os usuário de cada empresa quando os a Importação das Gems estiverer em uso.
    Exit Function
    '***************************************************************************************************************************
    If Not TabelaExiste("CargaSuperusUso") Then
            Ms = ""
            Ms = "ATENÇÃO! - TABELA DE CONTROLE DE ATIVIDADES DO USUÁRIO NÃO EXISTE" + Chr(13)
       Ms = Ms + "FAVOR ENTRAR EM CONTATO COM SUPORTE (LINNER) PARA VERIFICAÇÃO..."
       MsgSair = MsgBox(Ms, vbExclamation, "ATENÇÃO !!!")
       Exit Function
    End If
    '***************************************************************************************************************************
    BlqImp = False
    On Error Resume Next
    TblConsCarga = Nothing
    SQL = "SELECT COUNT(*),Usuario FROM CargaSuperusUso WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
    SQL = SQL + "AND Modulo IN (" + MSqlStr(TipoModuloSuperus) + ",'DADOSCADASTRAIS') GROUP BY USUARIO"
    Set TblConsCarga = AbreTabela.SqlSELECT(SQL)
    If Not TblConsCarga.EOF Then
        Ms = ""
        SQL = "SELECT Username,Terminal,Program,Status FROM V_$session WHERE Username = " + MSqlStr(TblConsCarga("Usuario")) + Chr(13)
        SQL = SQL + " AND Program IN ('Livro.exe','vb6.exe')"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        MAQUINA = TblCons("Terminal")
        Set TblCons = Nothing
        SQL = "SELECT Usuario FROM CargaSuperusUso WHERE Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + Chr(13)
        SQL = SQL + "AND Modulo IN (" + MSqlStr(TipoModuloSuperus) + ",'DADOSCADASTRAIS')"
        Set TblCons = AbreTabela.SqlSELECT(SQL)
        Usuario = TblCons("Usuario")
             Ms = "O MÓDULO DE INTEGRAÇÃO ENTRE SUPERUS E LINNER ENCONTRA-SE" + Chr(13)
        Ms = Ms + "EM USO POR OUTRO USUÁRIO DO SISTEMA, É NECESSÁRIO AGUARDAR" + Chr(13)
        Ms = Ms + "O TERMINO DE SUAS OPERAÇÕES PARA QUE SEJA LIBERADA A IMPORTAÇÃO" + Chr(13)
        Ms = Ms + "PARA OUTRO USUÁRIO." + Chr(13) + Chr(13)
        Ms = Ms + "VERIFIQUE O USO DO SISTEMA PELO USUÁRIO (" + Usuario + ") NA MÁQUINA (" + MAQUINA + ")"
        MsgSair = MsgBox(Ms, vbExclamation, "ATENÇÃO !!!")
        Set TblCons = Nothing
        BlqImp = True
    Else
        SQL = "INSERT INTO CargaSuperusUso (Usuario,Empresa,Modulo) VALUES (" + MSqlStr(UsuarioOracle) + Chr(13)
        SQL = SQL + "," + MSqlStr(TblWorkEmp("Empresa")) + "," + MSqlStr(TipoModuloSuperus) + ")"
        AbreTabela.SqlSELECT (SQL)
        BlqImp = False
    End If
End Function
