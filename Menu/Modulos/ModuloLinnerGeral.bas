Attribute VB_Name = "ModuloLinnerGeral"
Declare Function MShellcute Lib "shell32.dll" Alias "MShellcuteA" (ByVal hwnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long
Public Declare Sub mouse_event Lib "user32" (ByVal dwFlags As Long, ByVal dx As Long, ByVal dy As Long, ByVal cButtons As Long, ByVal dwExtraInfo As Long)
'*********************************************************************************************************************************
Global A                                                                        As Single
Global AAA                                                                      As String
Global AbreTabela                                                               As ClasseAcesso
Global Arquivo                                                                  As Connection
Global ArquivoCepPadrao                                                         As Connection
Global ArquivoMdb                                                               As Connection
Global ArquivoWorkEmp                                                           As Connection
Global AspTip                                                                   As String
Global AspTipMdb                                                                As String
Global CaminhoCliente                                                           As String
Global CaminhoGeraTxt                                                           As String
Global CaminhoImagemFormulario                                                  As String
Global CaminhoIntegrado                                                         As String
Global CaminhoOracle                                                            As String
Global ConexaoOracle                                                            As String
Global CaminhoRelatorio                                                         As String
Global CaminhoSistema                                                           As String
Global CaminhoSistemaTerceiros                                                  As String
Global Comando                                                                  As Command
Global Conn                                                                     As Variant
Global ContFin                                                                  As Integer
Global ContabilAnalitico                                                        As Boolean
Global Desenvolvimento                                                          As Boolean
Global EmpresaFixa                                                              As String
Global EmpresaUF                                                                As String
Global ErrNothing                                                               As Boolean
Global ExecSql                                                                  As Boolean
Global File_Exists                                                              As Boolean
Global Foco                                                                     As TextBox
Global FocoCmb                                                                  As ComboBox
Global FocoCmbPoint                                                             As Boolean
Global FocoForm                                                                 As Form
Global FocoIndex                                                                As Integer
Global FocoPoint, FocoPress                                                     As Boolean
Global HelpHtm                                                                  As String
Global IntegracaoTerceiros                                                      As Boolean
Global Link                                                                     As String
Global ListaDados                                                               As Object
Global LogoLinner                                                               As String
Global Matriz_Filial                                                            As Boolean
Global MenuOracle                                                               As Boolean
Global Mostrar                                                                  As String
Global NadaConsta                                                               As String
Global Opcao                                                                    As String
Global PastaLinner                                                              As String
Global RetVal                                                                   As Variant
Global SQL                                                                      As String
Global SQLEmpresa                                                               As String
Global SQLMdb                                                                   As String
Global SelData                                                                  As Boolean
Global SelDataBaixa                                                             As Boolean
Global SelDataCan                                                               As Boolean
Global SelDataFin                                                               As String
Global SelDataIni                                                               As String
Global SelDataSim                                                               As Boolean
Global SelDataSimples                                                           As Boolean
Global SelEmpresa                                                               As String
Global SelPeriodo                                                               As String
Global SenhaControle                                                            As Boolean
Global SenhaMdb                                                                 As String
Global SenhaOracle                                                              As String
Global SenhaUsuario                                                             As String
Global ServerOk                                                                 As String
Global ServicoLoja                                                              As String
Global ServicoMatriz                                                            As String
Global ServicoOracle                                                            As String
Global SistemaUso                                                               As String
Global SuperusIntegracao                                                        As Boolean
Global TblCepPadrao                                                             As Recordset
Global TblCons                                                                  As Recordset
Global TblEmpresa                                                               As Recordset
Global TblWorkEmp                                                               As Recordset
Global TipoEmpresa                                                              As String
Global TipoOracle                                                               As String
Global Transfer                                                                 As String
Global Transfer205                                                              As String
Global TransferGrid                                                             As String
Global TxtEditor                                                                As TextBox
Global Usuario                                                                  As String
Global UsuarioBanco                                                             As String
Global UsuarioBaseDados                                                         As String
Global UsuarioMachine                                                           As String
Global UsuarioOracle                                                            As String
Global UsuarioConexao                                                           As String
Global UsuarioLinner                                                            As String
Global UsuarioCodigo                                                            As String
Global UsuarioSenha                                                             As String
Global VerApur                                                                  As String
Global VersaoSist                                                               As String
Global VersaoSistema                                                            As String
Global VersionPro                                                               As String
Global WorkEmpData                                                              As Date
Global WorkEmpEmpresa                                                           As String
Global XmlBuffer                                                                As Integer
'*********************************************************************************************************************************
Global CustoOper(99)                                                            As Double
Global EmpresaMestre                                                            As String
Global LogArr                                                                   As String
Global LogCus                                                                   As String
Global LogMar                                                                   As String
Global LogPauta                                                                 As String
Global LogRed                                                                   As String
Global LogTab                                                                   As Boolean
Global MargemBurra                                                              As Boolean
'*********************************************************************************************************************************
Global LogContabil                                                              As Boolean
Global LogLivro                                                                 As Boolean
Global LogTimer                                                                 As Integer
'*********************************************************************************************************************************
Global FuncoesCBarraBibl000                                                     As BIBL000.CBarra
Global FuncoesCorretorBibl000                                                   As BIBL000.Corretor
Global FuncoesExisteBibl000                                                     As BIBL000.Existe
Global FuncoesGlobalBibl000                                                     As BIBL000.Global
Global FuncoesMascaraBibl000                                                    As BIBL000.Mascara
Global FuncoesPlSqlBibl000                                                      As BIBL000.PlSql
Global FuncoesSenhaBibl000                                                      As BIBL000.Senha
Global FuncoesShellBibl000                                                      As BIBL000.Shell
Global FuncoesSqlLdrBibl000                                                     As BIBL000.SqlLdr
Global FuncoesTabelaTmpBibl000                                                  As BIBL000.TabelaTmp
Global FuncoesTimerBibl000                                                      As BIBL000.Timer
'*********************************************************************************************************************************

Public Function AbrirLiberacao() As Boolean
    '****************************************************************************************************************************
    PastaLinner = "C:\Linner\"
    '****************************************************************************************************************************

    '----------------------------------------------------------------
    Set FuncoesCBarraBibl000 = New BIBL000.CBarra
    Set FuncoesCorretorBibl000 = New BIBL000.Corretor
    Set FuncoesExisteBibl000 = New BIBL000.Existe
    Set FuncoesGlobalBibl000 = New BIBL000.Global
    Set FuncoesMascaraBibl000 = New BIBL000.Mascara
    Set FuncoesPlSqlBibl000 = New BIBL000.PlSql
    Set FuncoesSenhaBibl000 = New BIBL000.Senha
    Set FuncoesShellBibl000 = New BIBL000.Shell
    Set FuncoesSqlLdrBibl000 = New BIBL000.SqlLdr
    Set FuncoesTabelaTmpBibl000 = New BIBL000.TabelaTmp
    Set FuncoesTimerBibl000 = New BIBL000.Timer
    '----------------------------------------------------------------
    If Not (ArquivExiste("C:\Linner")) Then
        MkDir ("C:\Linner")
    End If
    MenuOracle = False
    '********************************************************************************************************************
    '************************** CONEXÃO *********************************************************************************
    '********************************************************************************************************************
    
    VerifiqueServico
    
    
    '----------------------------------------------------------------
    FuncoesPlSqlBibl000.PropCaminhoCliente = CaminhoCliente
    FuncoesPlSqlBibl000.PropCaminhoOracle = CaminhoOracle
    FuncoesPlSqlBibl000.PropSenhaOracle = SenhaOracle
    FuncoesPlSqlBibl000.PropServicoOracle = ServicoOracle
    FuncoesPlSqlBibl000.PropUsuarioOracle = UsuarioOracle
    '----------------------------------------------------------------


End Function
Public Sub VerifiqueServico()
    '********************************************************************************************************************
    On Error Resume Next
    '********************************************************************************************************************
    Arq = "C:\Integrado\Servico\Servico.Ora"
    If Not (ArquivExiste(Arq)) Then Arq = "F:\Integrado\Servico\Servico.Ora"
    If Not (ArquivExiste("F:\Integrado")) Then MsgBox " Não foi encontrado o caminho F:\Integrado, revise a instalação do sistema.": End
    If Not (ArquivExiste(Arq)) Then MsgBox " Não foi encontrado o arquivo " + Arq + ", revise a instalação do sistema.": End
    '********************************************************************************************************************
    ArqTmp = Replace(Arq, ".Ora", ".Bco")
    Open ArqTmp For Output As #99
    Open Arq For Input As #100
    While Not (EOF(100))
        Line Input #100, WW
        If Len(Trim(WW)) <> 0 Then Print #99, Trim(WW)
    Wend
    Close #99
    Close #100
    '********************************************************************************************************************
    Kill Arq
    Name ArqTmp As Arq
    '********************************************************************************************************************
1000
    '********************************************************************************************************************
    Open Arq For Input As #100
    '********************************************************************************************************************
    Line Input #100, WW: FrmSenha.TxtServico = UCase(Trim(WW)): ConexaoOracle = UCase(Trim(WW))
    Line Input #100, WW: CaminhoOracle = UCase(Trim(WW))
    Line Input #100, WW: CaminhoIntegrado = UCase(Trim(WW))
    Line Input #100, WW: ServicoOracle = UCase(Trim(WW))
    ServicoOracle = ConexaoOracle
    Line Input #100, WW: EmpresaFixa = UCase(Trim(WW))
    Line Input #100, WW: TipoOracle = UCase(Trim(WW))
    Line Input #100, WW: ServicoMatriz = UCase(Trim(WW))
    Line Input #100, WW: ServicoLoja = UCase(Trim(WW))
    Line Input #100, WW: CaminhoCliente = UCase(Trim(WW))
    Line Input #100, WW: CaminhoSistemaTerceiros = UCase(Trim(WW))
   'If EOF(100) Then
   '   Close 100
   '   Open Arq For Append As #100
   '   Print #100, "WINDOWS"
   '   Print #100, "ORACLE"
   '   Close 100
   '   GoTo 1000
   'End If
   'Line Input #100, WW: CaminhoSO = UCase(Trim(WW))
   'If EOF(100) Then
   '   Close 100
   '   Open Arq For Append As #100
   '   Print #100, "ORACLE"
   '   Close 100
   '   GoTo 1000
   'End If
    WW = "": Line Input #100, WW: WindowsLinux = UCase(Trim(WW))
    WW = "": Line Input #100, WW: UsuarioBanco = UCase(Trim(WW))
    WW = "": Line Input #100, WW: UsuarioConexao = MLeft(UCase(Trim(WW)), "/"): UsuarioBaseDados = MRight(Trim(WW), "/")
    If Trim(UsuarioConexao) = "" Then UsuarioConexao = "LINNER"
    '********************************************************************************************************************
    Close 100
    '********************************************************************************************************************
    On Error GoTo 0
    '********************************************************************************************************************
End Sub
Public Function FecharLiberacao(Ativar As String)
   If Desenvolvimento = True And UsuarioOracle <> "" And SenhaOracle <> "" And ServicoOracle <> "" Then
        Open "C:\LINNER\Libera.Sen" For Output As 1
        Print #1, UsuarioOracle
        Print #1, SenhaOracle
        Print #1, ServicoOracle
        Print #1, UsuarioSenha
        Print #1, UsuarioLinner
        Close
        Exit Function
    End If
    If UCase(Ativar) = UCase("Sair") Then
         If ArquivExiste("C:\LINNER\Libera.Sen") Then
            Kill "C:\LINNER\Libera.Sen"
            Arquivo.Close
            Close
            Exit Function
         End If
         Arquivo.Close
         Close
         Exit Function
    End If
    Open "C:\LINNER\Libera.Sen" For Output As 1
    Print #1, UsuarioOracle
    Print #1, SenhaOracle
    Print #1, ServicoOracle
    Print #1, UsuarioSenha
    Print #1, UsuarioLinner
    Close #1
    If Ativar <> "" Then
        Arq = Ativar
        RetVal = Shell(Arq, vbNormalFocus)
    End If
    On Error Resume Next
    Arquivo.Close
    Close
    Exit Function
End Function
'*********************************************************************************************************************************
'*********************************************************************************************************************************
'*********************************************************************************************************************************
Public Function AtivarMdi()
    Dim Titulo                                                                      As String
    On Error Resume Next
    '*****************************************************************************************************************************
    SistemaUso = UCase(MLeft(FrmSenha.Caption + " ", " "))
    If TblWorkEmp.EOF Then
        SQL = " INSERT INTO T" + UsuarioCodigo + "_WorkEmp" + "(Empresa,Data,Fantasia)"
        SQL = SQL + " VALUES ("
        SQL = SQL + MSqlStr("01") + ", "
        SQL = SQL + " TRUNC(SYSDATE) " + ", "
        SQL = SQL + MSqlStr("LINNER") + ") "
        AbreTabela.SqlSELECT (SQL)
    End If
    '*****************************************************************************************************************************
    SQL = " SELECT * FROM T" + UsuarioCodigo + "_WorkEmp"
    Set TblWorkEmp = AbreTabela.SqlSELECT(SQL)
    '*****************************************************************************************************************************
    IntegracaoTerceiros = True
    '*****************************************************************************************************************************
    If TabelaExiste("VI_DBLINK") Then
        Link = "@LinnerSuperus"
    Else
        Link = ""
    End If
    '*****************************************************************************************************************************
    MDIForm1.LblData = Format(CDate(TblWorkEmp("Data")), "DD/MM/YY")
    MDIForm1.StatusBar1.Panels(3) = CStr(TblWorkEmp("Empresa")) + " - " + TblWorkEmp("Fantasia") + " - " + CStr(TblWorkEmp("Data"))
    '*****************************************************************************************************************************
    If ArquivExiste("F:\Integrado\Servico\LogoOra.jpg") Then
        MDIForm1.Picture = LoadPicture("F:\Integrado\Servico\LogoOra.jpg")
    End If
    '*****************************************************************************************************************************
    SQL = " SELECT * FROM LivCadEmpresa WHERE Codigo  = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblConsTipoEmpresa = AbreTabela.SqlSELECT(SQL)
    If Not (TblConsTipoEmpresa.EOF) Then
        TipoEmpresa = TblConsTipoEmpresa("Tipo")
    End If
    Set TblConsTipoEmpresa = Nothing
    '*****************************************************************************************************************************
    SQL = " SELECT E.Tipo AS Tipo,C.UF AS UF FROM CadEmpresa E,Cep C WHERE E.Cep = C.Codigo AND   E.Codigo = " + MSqlStr(TblWorkEmp("Empresa"))
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    If TblCons("Tipo") = "I" Then TipoOracle = "INDUSTRIA"
    If TblCons("Tipo") = "C" Then TipoOracle = "COMERCIO"
    If TblCons("Tipo") = "V" Then TipoOracle = "VAREJO"
    If TblCons("Tipo") = "T" Then TipoOracle = "TRANSFORMACAO"
    EmpresaUF = TblCons("UF")
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    ArqC = UCase("C:\Integrado\" + CaminhoOracle + "\" + MChrDos(App.EXEName, False) + ".Exe")
    '*****************************************************************************************************************************
    On Error GoTo 0
    MDIForm1.Show: DoEvents
    '*****************************************************************************************************************************
    If Val(Right(ServicoLoja, 2)) = 0 Then
        ServicoLoja = ServicoLoja + TblWorkEmp("Empresa")
    End If
    '*****************************************************************************************************************************
    If UsuarioBanco = "ORACLE" Then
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
    End If
    '*****************************************************************************************************************************
    Matriz_Filial = MatrizFilial
    '*****************************************************************************************************************************
    ProdutoFormacao
    '*****************************************************************************************************************************
    SuperusIntegracao = True
    '*****************************************************************************************************************************
    On Error Resume Next
    If Desenvolvimento = True Then
        Ver = CStr(FileDateTime(App.Path + "\" + App.EXEName + ".vbp"))
    Else
        Ver = CStr(FileDateTime(App.Path + "\" + App.EXEName + ".Exe"))
    End If
    Ver = Left(Ver, 5) + "-" + Mid(Ver, 12, 5)
    On Error GoTo 0
    '*****************************************************************************************************************************
    SQL = "SELECT VersaoExecutavel FROM Instalacao"
    Set TblCons = AbreTabela.SqlSELECT(SQL)
    VersionBanco = TblCons(0)
    Set TblCons = Nothing
    '*****************************************************************************************************************************
    MDIForm1.Caption = App.EXEName + MMsn("   -    USUÁRIO : " + UsuarioCodigo + "-" + UsuarioLinner + "  VERSÃO : " + Ver, 1) + "   SPRINT : " + VersionPro + "   BANCO : " + Replace(PFormat(VersionBanco, "{##:##:##}"), ":", ".")
    '*****************************************************************************************************************************
End Function


