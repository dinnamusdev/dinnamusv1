Attribute VB_Name = "Transmissor_Integracao"
Private dDaoIntegracao As New DAO_DinnamuS.conexao
Private Function getDaoIntegracao() As DAO_DinnamuS.conexao
On Error GoTo djskdjsk


If Not dDaoIntegracao.bConexaoOK Then
    dDaoIntegracao.AbrirConexaoUniversal True
End If

Set getDaoIntegracao = dDaoIntegracao

Exit Function
djskdjsk:
MsgBox Err.Description
End Function

Public Function Transmissor_ColocarArquivoNaFila(cNomeModulo As String, nCodigoRegistro As Long, cNomeArquivo As String, nLojaDestino As Integer, nLojaAtual As Integer, dDataEnvio As Date) As Boolean
On Error GoTo skdjskjd
Dim cEmail As String
Dim gerenciarFila As New FUNCOES_EXTRAS.FilaEnvio
Dim gerenciarFila_Arquivo As New FUNCOES_EXTRAS.FilaEnvioArquivo
gerenciarFila_Arquivo.Data = date & " " & Time
gerenciarFila_Arquivo.IDRegistro = nCodigoRegistro
gerenciarFila_Arquivo.NomeModulo = cNomeModulo
gerenciarFila_Arquivo.NomeArquvo = cNomeArquivo
gerenciarFila_Arquivo.Loja = nLojaAtual
cEmail = Transmissor_PegarEmailLoja(nLojaAtual, nLojaDestino)

If Len(Trim(cEmail)) = 0 Then
   MsgBox "Não existe um email cadastrado para a Loja de Destino", vbExclamation, "TRANSMISSOR ONLINE"
   Exit Function
End If

gerenciarFila_Arquivo.cl_FilaEnvioTransmitir.Add dDataEnvio, nLojaDestino, Transmissor_PegarEmailLoja(nLojaAtual, nLojaDestino)

Transmissor_ColocarArquivoNaFila = IIf(gerenciarFila.ColocarNaFila(gerenciarFila_Arquivo) > 0, True, False)


Exit Function
skdjskjd:
MsgBox Err.Description
End Function


Public Function Transmissor_PegarEmailLoja(nCodigoLojaAtual As Integer, Optional nCodigoLoja As Integer) As String
On Error GoTo skdjskjd

Dim rstTMp As New ADODB.Recordset
Dim cEmail As String
Set rstTMp = getDaoIntegracao.GerarResultSet("select isnull(emailprincipal,'') emailprincipal  ,isnull(emailsecundario,'') emailsecundario from  Transmissor_Enviar_Arquivo_CFG_EmailLojas where lojaatual =" & nCodigoLojaAtual & IIf(nCodigoLoja > 0, " and loja=" & nCodigoLoja, ""))
With rstTMp
    If .RecordCount > 0 Then
       While Not .EOF
            cEmail = cEmail & IIf(Len(Trim(cEmail)) > 0, ";", "") & .Fields("emailprincipal").Value & IIf(.Fields("emailsecundario").Value <> "", ";" & .Fields("emailsecundario").Value, "")
            .MoveNext
       Wend
    End If
End With

Transmissor_PegarEmailLoja = cEmail

Exit Function
skdjskjd:
MsgBox Err.Description

End Function
