Attribute VB_Name = "Modulo_Status"
Global ControlForm As Form
Global ControlFormOk As Boolean
Global ControlFormSize As Boolean
Global vEmpRetorno As String
Sub MensStatusBar(Mens As String)
    MDIForm1.StatusBar1.Panels(4) = Mens
End Sub
Public Function VerificaAssociacaoEmpresa(CodidoEmp As String) As Boolean
    
    '****************************************************************************************************************************
    SQL = " SELECT * FROM CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE Codigo <='50'" + Chr(13)
    If EmpresaContabilOk = True Then SQL = SQL + " AND   Codigo IN (SELECT Associacao FROM CadEmpresaGrupo WHERE Sistema = " + MSqlStr(UCase("Contabilidade")) + " AND Empresa = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
    SQL = SQL + " ORDER BY Codigo"
    Set TblConsFun = AbreTabela.SqlSELECT(SQL)
    
    If TblConsFun.EOF = False Then
        VerificaAssociacaoEmpresa = True
        Set TblConsFun = Nothing
        Exit Function
    End If
    Set TblConsFun = Nothing
    
    SQL = " SELECT * FROM CadEmpresa" + Chr(13)
    SQL = SQL + " WHERE Codigo <='50'" + Chr(13)
    If EmpresaContabilOk = True Then SQL = SQL + " AND   Codigo IN (SELECT Empresa FROM CadEmpresaGrupo WHERE Sistema = " + MSqlStr(UCase("Contabilidade")) + " AND Associacao = " + MSqlStr(TblWorkEmp("Empresa")) + ")" + Chr(13)
    SQL = SQL + " ORDER BY Codigo"
    Set TblConsFun = AbreTabela.SqlSELECT(SQL)
        
    If TblConsFun.EOF = False Then
        vEmpRetorno = LTrim(TblConsFun("Codigo"))
        VerificaAssociacaoEmpresa = False
    Else
        VerificaAssociacaoEmpresa = True
    End If
    Set TblConsFun = Nothing
    
    Exit Function
    '****************************************************************************************************************************
End Function
