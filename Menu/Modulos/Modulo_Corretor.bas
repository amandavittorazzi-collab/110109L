Attribute VB_Name = "Modulo_Corretor"
Public Function Dicionario(DicionarioTabela As String, Origem As String, Destino As Boolean)
    Dicionario = FuncoesCorretorBibl000.Mod_Dicionario(AbreTabela, DicionarioTabela, Origem, Destino)
End Function
Public Function CheckSpelling(ByVal T As String)
    CheckSpelling = FuncoesCorretorBibl000.Mod_CheckSpelling(T)
End Function
Public Function Corretor(ByVal Cpo As String) As String
    Corretor = FuncoesCorretorBibl000.Mod_Corretor(Cpo)
End Function




