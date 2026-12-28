Attribute VB_Name = "Module3"
Public Solicitacao_Mensagem As String
Public Solicitacao_CodigoLoja As Integer
Public Solicitacao_Usuario As Double
Function SolicitacoesRealizadas(nLojaAtual As Integer) As ADODB.Recordset
On Error GoTo skdsjkd
Dim cSQL As String
Dim rstTmp As New ADODB.Recordset
cSQL = "SELECT     tsem.id, tsem.Loja, tsem.status," & _
                      "tsem.DataHoraSolicitacao, tsem.LojasDestino," & _
                      "u.nome AS OperadorSolicitou " & _
"FROM         Transmissor_SolicitacaoEnvioMovimento tsem INNER JOIN " & _
                      "usuario u ON tsem.OperadorSolicitou = u.codigo where  loja=" & nLojaAtual & " order by tsem.id desc "

Set rstTmp = getDao.GerarResultSet(cSQL)

Set SolicitacoesRealizadas = rstTmp

Exit Function
skdsjkd:
MsgBox Err.Description

End Function


Function Solicitacao_TodasAsLojas(nLojaAtual As Integer, nUsuario As Double) As Boolean
On Error GoTo skdsjkd

Dim cSQL As String
Dim rstTmp As New ADODB.Recordset

Set rstTmp = getDao.GerarResultSet("select codigo from lojas where codigo<>" & nLojaAtual)
If rstTmp.RecordCount > 0 Then
   rstTmp.MoveFirst
   Dim Lojas As String
   While Not rstTmp.EOF
        Lojas = Lojas & IIf(Lojas <> "", ",", "") & rstTmp.Fields("codigo").Value
   
        rstTmp.MoveNext
   Wend
   
    Solicitacao_TodasAsLojas = Solicitacao(nLojaAtual, Lojas, nUsuario)

End If
Exit Function
skdsjkd:
MsgBox Err.Description

End Function

Function Solicitacao(nLojaAtual As Integer, Lojas As String, nUsuario As Double) As Boolean
On Error GoTo skdsjkd

Dim cSQL As String
If getDao.GerarResultSet("select 1 from Transmissor_SolicitacaoEnvioMovimento where loja=" & nLojaAtual & " and status is null").RecordCount > 0 Then
    Solicitacao_Mensagem = "Já existe uma solicitação aguardando transmissão"
    Exit Function
End If


cSQL = "insert into Transmissor_SolicitacaoEnvioMovimento( id, Loja, DataHoraSolicitacao, OperadorSolicitou, LojasDestino) values " & _
"( " & getDao.GerarNovoCodigoTabela(getDao.GetObjetoConexao, "Transmissor_SolicitacaoEnvioMovimento") & _
"," & nLojaAtual & ", getdate(), " & nUsuario & ", '" & Lojas & "')"

Solicitacao = getDao.ExecutaSQL(cSQL)

Exit Function
skdsjkd:
MsgBox Err.Description

End Function


Public Function SolicitarTransmissao(nCodigoLojas As Integer, nUsuario As Double) As Boolean
On Error GoTo kjfdkj

Dim rstTmp As New ADODB.Recordset

Solicitacao_Mensagem = ""

Set rstTmp = getDao.GerarResultSet("select isnull(codigolojamatriz,0) codigolojamatriz from lojas where codigo=" & nCodigoLojas)
With rstTmp
    If .RecordCount > 0 Then
       If .Fields("codigolojamatriz").Value = 0 Then 'Matriz enviar para todas as filiais
           SolicitarTransmissao = Solicitacao_TodasAsLojas(nCodigoLojas, nUsuario)
       Else ' filial envia para a matriz
            SolicitarTransmissao = Solicitacao(nCodigoLojas, .Fields("codigolojamatriz").Value, nUsuario)
       End If
    End If
End With

If Not SolicitarTransmissao And Solicitacao_Mensagem <> "" Then
    MsgBox Solicitacao_Mensagem, vbExclamation, "Solicitação Transmissão"
Else
    MsgBox "Solicitação de Transmissão realizada com sucesso", vbInformation, "Solicitação Transmissão"
End If

Exit Function
kjfdkj:
MsgBox Err.Description
End Function



