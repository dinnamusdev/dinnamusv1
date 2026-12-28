Attribute VB_Name = "Module2"

Public bSelecaoSimples As Boolean
Public clArquivosSelecionadosMod  As New Collection
Public BIgnorarVerificacaoProdutoEstoqueBloq As Boolean
Public pImpressoraSelecionada As Printer
Public cClienteRetorno As New Cliente


Function contarCaracteres(texto As String, caracter As String) As Integer
On Error GoTo skdjsk

contarCaracteres = Len(texto) - Len(Replace(texto, caracter, ""))

Exit Function
skdjsk:
MsgBox Err.Description


End Function



Function Round2(valor, casa)
On Error GoTo skjskjdk

Round2 = Int(valor * 10 ^ casa + 1 / 2) / 10 ^ casa



Exit Function
skjskjdk:
MsgBox Err.Description

End Function

