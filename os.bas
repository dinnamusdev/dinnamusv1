Attribute VB_Name = "os"
Function Atendimento_Reabertura_OS(nCodigoVenda As Double) As Boolean
On Error GoTo dskdjskd

Dim cStringSQL As String

cStringSQL = "update atendimento set situacao='Em Execução' , conclusao='01/01/1900' where codigo=" & nCodigoVenda
 
cnConexaoUniversal.Execute cStringSQL

Atendimento_Reabertura_OS = True

Exit Function
dskdjskd:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Reabertura_OS", vbInformation

End Function
Function Atendimento_ExcluirFormaPagamento_OS(cCodigoRecebimento As String, nLoja As Integer, cSituacaoRecebimento As String, cControleParcela As String) As Boolean
On Error GoTo skdjskdjsk

Dim cDadosForma As Variant

cDadosForma = Split(cCodigoRecebimento, "-")

If cSituacaoRecebimento = "Caixa OK" Then

   If Not Atendimento_Exluir_Registro_Caixa_OS(cCodigoRecebimento, nLoja) Then Exit Function
   
End If

If Not Atendimento_Excluir_ChequeOrc_Os(cCodigoRecebimento) Then Exit Function
   
If Not Atendimento_Reabertura_OS(CDbl(cDadosForma(0))) Then Exit Function
 
If Not Atendimento_Excluir_Pagto_Servico(CDbl(cDadosForma(0)), CDbl(cDadosForma(1)), cControleParcela) Then Exit Function


Atendimento_ExcluirFormaPagamento_OS = True

Exit Function
skdjskdjsk:
 

End Function

