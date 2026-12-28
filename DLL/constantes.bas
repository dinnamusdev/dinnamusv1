Attribute VB_Name = "constantes"
Public Const cMensagemVendaNaoConcluida    As String = "Não foi possivel iniciar o processo de venda" & vbCrLf & vbCrLf & "Por favor Tente novamente. Caso o problema persista , entre em contato com o SUPORTE DINNAMUS"
Public Const cMensagemOSNAOConcluida   As String = "Não foi possivel iniciar o processamento da OS" & vbCrLf & vbCrLf & "Por favor Tente novamente. Caso o problema persista, entre em contato com o SUPORTE DINNAMUS"
Public Const cMensagemProcedimentoOK As String = "Procedimento realizado com sucesso !!!"
Public Const cMensagemProcedimentoNaoConcluido As String = "Procedimento não realizado . Favor tentar novamente"
Public Const cMensagemServidorBancoSemComunicacao As String = "Não foi possível estabelecer comunicação com o servidor de banco de dados!!!"
Public Const cMensagemContateOSuporte As String = "Tente novamente . Caso o problema persista ,contate o Suporte DTI"


Function teste()

Dim ddaoDinnamus As New DAO_DinnamuS.Conexao

ddaoDinnamus.AbrirConexaoUniversal True, 1, True

End Function
