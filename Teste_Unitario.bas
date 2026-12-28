Attribute VB_Name = "Teste_Unitario"
Public Function Teste_Unit()

Dim bRetorno As Boolean
'Teste com gerenciamento de transacao
Dim i As Double
For i = 2 To 122750

'    bRetorno = Atendimento_CancelarCotacao(i, 1, 1, "Motivo de Teste " & i, date, Time, True, True)
    
    If Not bRetorno Then
       Debug.Print "Falha na Execução do teste " & i
       Debug.Print Atendimento_CancelarCotacao_MensagemErro
    Else
        Debug.Print "Teste executado com sucesso " & i
    End If
        
Next




End Function
