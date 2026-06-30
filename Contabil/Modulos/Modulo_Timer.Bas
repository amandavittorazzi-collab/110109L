Attribute VB_Name = "Modulo_Timer"
Public Function TimeInicial(ByVal Registros As Double) As String
    TimeInicial = FuncoesTimerBibl000.Mod_TimeInicial(Registros)
End Function
Public Function TimeRestante(ByVal Registros As Double) As String
    TimeRestante = FuncoesTimerBibl000.Mod_TimeRestante(Registros)
End Function

