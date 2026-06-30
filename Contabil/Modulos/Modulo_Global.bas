Attribute VB_Name = "Modulo_Global"
Public Function PB_001(ByRef Empresa As String)
     PB_001 = FuncoesGlobalBibl000.Mod_PB_001(Comando, Arquivo, Empresa)
End Function
Public Function PrecoArredondado(ByVal Preco As String) As Double
     PrecoArredondado = FuncoesGlobalBibl000.Mod_PrecoArredondado(Preco)
End Function
Public Function SqlChr(Valor As String) As String
    SqlChr = FuncoesGlobalBibl000.Mod_SqlChr(Valor)
End Function

