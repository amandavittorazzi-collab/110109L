Attribute VB_Name = "Modulo_Xml"
Public Function Tab_Xlm_Write(ByVal Xml As String)
    Dim ALoopXm As Double
    Dim Seq As Integer
    Dim SqlXml As String
    Dim XmlSeq As String
    '****************************************************************************************************************************
    SqlXml = "DELETE Xml_Seq"
    AbreTabela.SqlSELECT (SqlXml)
    '****************************************************************************************************************************
    Seq = 0
    '****************************************************************************************************************************
    For ALoopXm = 1 To Len(Xml) Step 2000
        '************************************************************************************************************************
        Seq = Seq + 1
        '************************************************************************************************************************
        SqlXml = "INSERT INTO Xml_Seq (Sequencia,Xml) VALUES (" + Chr(13)
        SqlXml = SqlXml + MSqlStr(PFormat(Seq, "####")) + ","
        SqlXml = SqlXml + "'" + Mid(Xml, ALoopXm, 2000) + "'" + ")"
        AbreTabela.SqlSELECT (SqlXml)
        '************************************************************************************************************************
    Next ALoopXm
    '****************************************************************************************************************************
    SqlXml = "DELETE Xml"
    AbreTabela.SqlSELECT (SqlXml)
    '****************************************************************************************************************************
    SqlXml = "SELECT Sequencia,Xml FROM Xml_Seq ORDER BY Sequencia"
    Set TblConsSqlXml = AbreTabela.SqlSELECT(SqlXml)
    If Not (TblConsSqlXml.EOF) Then
        TblConsSqlXml.MoveFirst
        While Not (TblConsSqlXml.EOF)
            If TblConsSqlXml("Sequencia") = "0001" Then
               SqlXml = "INSERT INTO Xml (Xml) VALUES ('" + TblConsSqlXml("Xml") + "')"
               AbreTabela.SqlSELECT (SqlXml)
            Else
               SqlXml = "UPDATE Xml SET Xml = Xml ||'" + TblConsSqlXml("Xml") + "'"
               AbreTabela.SqlSELECT (SqlXml)
            End If
            TblConsSqlXml.MoveNext
        Wend
    End If
    Set TblConsSqlXml = Nothing
    '****************************************************************************************************************************
End Function
