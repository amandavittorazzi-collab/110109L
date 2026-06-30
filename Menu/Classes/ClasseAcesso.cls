VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ClasseAcesso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Public Function SqlSELECTMdb(ByVal SQL As String, _
Conexao As Connection) As ADODB.Recordset
Set SqlSELECTMdb = New Recordset
SqlSELECTMdb.CursorLocation = adUseClient
SqlSELECTMdb.CursorType = adOpenDynamic
SqlSELECTMdb.LockType = adLockOptimistic
SqlSELECTMdb.ActiveConnection = Conexao
SqlSELECTMdb.Source = SQL
On Error GoTo Erros
SqlSELECTMdb.Open
On Error GoTo 0
Exit Function
Erros:
If ErrSql = False Then
MsgBox MMsn("Informe a Linner ou ao departamento de Informática a seguinte mensagem ...", 4) + Chr(13) + Chr(13) + UCase("Erro : " + Err.Description + Chr(13) + Chr(13) + Chr(13) + SQL), vbCritical + vbOKOnly, "Atenção !!!"
End
End If
ErrSql = False
End Function
Public Function SqlSELECT(ByVal SQL As String, _
Optional LocalCursor As CursorLocationEnum = adUseServer, _
Optional TipoCursor As CursorTypeEnum = adOpenDynamic, _
Optional Travamento As LockTypeEnum = adLockOptimistic, _
Optional Tipo As CommandTypeEnum = adCmdText) As ADODB.Recordset

Dim NotaErro As String
Dim SQLErro As String
Dim TblConsErro As Recordset
'****************************************************************************************************************************
If SQL = "" Then
Screen.MousePointer = 0
Exit Function
End If
'****************************************************************************************************************************
If UsuarioBanco = "ORACLE" Then SQL = Replace(SQL, "@@", "")
If UsuarioBanco = "ORACLE" Then SQL = Replace(SQL, "@#$@", "")
If UsuarioBanco = "PG" Then SQL = TradutorPG(SQL)
'****************************************************************************************************************************
Dim SQLExec  As String
If SQL = "" Then
    Exit Function
End If
SQLExec = ReplaceAll(SQL, Chr(13), " ")
SQLExec = ReplaceAll(SQLExec, Chr(10), " ")
'****************************************************************************************************************************

'****************************************************************************************************************************
'NAO USE DoEvents
'****************************************************************************************************************************

1000
'****************************************************************************************************************************
Set SqlSELECT = New Recordset
If InStr(UCase(SQLExec), UCase(" INSERT FORCE INTO")) <> 0 Then
SQLExec = Replace(UCase(SQLExec), UCase(" INSERT FORCE INTO"), UCase(" INSERT INTO"))
SqlInstrErr = True
Else
SqlInstrErr = False
End If
If UsuarioBanco = "PG" Then
SqlSELECT.CursorLocation = adUseClient
SqlSELECT.ActiveConnection = Arquivo
SqlSELECT.Source = SQLExec
Else
If ServerOk = "OK" Or UsuarioBanco = "ORACLE" Then
SqlSELECT.CursorLocation = LocalCursor
SqlSELECT.CursorType = TipoCursor
SqlSELECT.LockType = Travamento
SqlSELECT.ActiveConnection = Arquivo
SqlSELECT.Source = SQLExec
End If
End If
'****************************************************************************************************************************
'NAO USE DoEvents
'****************************************************************************************************************************
On Error GoTo Erros
ErrPk = False
If InStr(UCase(SQL), "GRANT") <> 0 Then On Error Resume Next
If InStr(UCase(SQL), "SET ROLE") <> 0 Then On Error Resume Next
If InStr(UCase(SQL), "DROP") <> 0 Then On Error Resume Next
If InStr(UCase(SQL), "CREATE GLOBAL TEMPORARY TABLE") <> 0 Then On Error Resume Next
If InStr(UCase(SQL), "CREATE INDEX") <> 0 Then On Error Resume Next
If InStr(UCase(SQL), "ALTER TABLE") <> 0 Then On Error Resume Next
If InStr(UCase(SQL), "PURGE") <> 0 Then On Error Resume Next
If InStr(UCase(SQL), "CREATE PUBLIC SYNONYM") <> 0 Then On Error Resume Next
SqlSELECT.Open
10

On Error GoTo 0
ErrSqlOk = False
'****************************************************************************************************************************
ErrStatus = ""
'****************************************************************************************************************************
ErrNothing = False
'****************************************************************************************************************************
Exit Function
Erros:
'****************************************************************************************************************************
If ErrNoStop = True Then
SQLLog = " INSERT INTO LivOperRxSimusLog (Modulo,Descricao,Ocorrencia) VALUES (" + MSqlStr(ErrModule) + "," + MSqlStr(UCase(Err.Description)) + "," + MSqlStr(Left(Replace(Replace(ReplaceAll(Trim(SQL), "  ", " "), Chr(13), ""), Chr(10), ""), 2048)) + ")"
AbreTabela.SqlSELECT (SQLLog)
Exit Function
End If
If ErrNothing = True Then
ErrNothing = False
Exit Function
End If
'****************************************************************************************************************************
DescricaoErro = Err.Description
'****************************************************************************************************************************
Dim SqlTmp  As String
SqlTmp = ReplaceAll(SQL, Chr(13) + Chr(10) + Chr(13) + Chr(10), Chr(13) + Chr(10))
SqlTmp = ReplaceAll(SqlTmp, Chr(13) + Chr(13), Chr(13))
SQL = SqlTmp
'****************************************************************************************************************************
If ErrSqlOk = True Then GoTo 2000
'****************************************************************************************************************************
Clipboard.Clear
Clipboard.SetText (SQL)
'****************************************************************************************************************************
If Left(DescricaoErro, 9) = "ORA-00001" And ErrStatus = MLeft(MRight(DescricaoErro, "."), ")") Then
ErrSqlOk = False
ErrSql = False
Exit Function
End If
'****************************************************************************************************************************
If Left(DescricaoErro, 9) = "ORA-38029" Then
'OBJECT STATISTICS ARE LOCKED
Exit Function
End If
If ErrPk = True And Left(DescricaoErro, 9) = "ORA-00001" Then
Exit Function
End If
ErrPk = False
If SqlInstrErr = True Then
Exit Function
End If
If ErrSql = False Then
If Left(DescricaoErro, 9) = "ORA-02292" Then
MsgBox "ERRO DE INTEGRIDADE..." + Chr(13) + Chr(13) + MOcor_Entre(DescricaoErro, "(", ")", 1), vbCritical + vbOKOnly, "Atenção !!!"
Exit Function
End If
If Left(DescricaoErro, 9) = "ORA-03113" Or Left(DescricaoErro, 9) = "ORA-03114" Or Left(DescricaoErro, 9) = "ORA-12560" Then
Ms = "O Sistema perdeu a Comunicação com o Servidor." + Chr(13) + Chr(13)
Ms = Ms + "Aguarde alguns segundos e Tente Novamente ..." + Chr(13) + Chr(13)
Ms = Ms + "Deseja tentar Restabelecer a Comunicação ????"
Msg = MsgBox(Ms, vbExclamation + vbYesNo + vbDefaultButton1, "Atenção !!!")
If Msg = vbNo Then End: Exit Function
SqlAnt = SQL
Main
SQL = SqlAnt
Resume 1000
Exit Function
End If
If DescricaoErro = "ORA-00942: table or view does not exist" Then
MsgBox UCase("Informe a Linner ou ao departamento de Informática a seguinte mensagem ...") + Chr(13) + Chr(13) + UCase("Tabela Inexistente !!!" + Chr(13) + Chr(13) + SQL), vbCritical + vbOKOnly, "Atenção !!!"
If ArquivExiste("D:\Programas_VB\Integrado\" + "Geral" + "Livro\Livro.vbp") Then
Msg = MsgBox("Deseja continuar ???", vbCritical + vbYesNo + vbDefaultButton2, "Atenção !!!")
If Msg = vbNo Then End
Else
End
End If
Else
MsgBox UCase("Informe a Linner ou ao departamento de Informática a seguinte mensagem ...") + Chr(13) + Chr(13) + UCase("Erro : " + DescricaoErro + Chr(13) + Chr(13) + Chr(13) + SQL), vbCritical + vbOKOnly, "Atenção !!!"
If ArquivExiste("D:\Programas_VB\Integrado\Geral\Menu\Menu.vbp") Then
Msg = MsgBox("Deseja continuar ???", vbCritical + vbYesNo + vbDefaultButton2, "Atenção !!!")
If Msg = vbNo Then End
Else
End
End If
End If
End If
ErrSqlOk = False
2000
ErrSql = False
End Function
