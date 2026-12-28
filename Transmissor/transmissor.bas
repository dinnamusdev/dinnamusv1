Attribute VB_Name = "Consultas"

Public rstCFG As New ADODB.Recordset
Public rstCFG_Email As New ADODB.Recordset
Private dDaoIntegrador As New DAO_DinnamuS.Conexao
Function getDao() As DAO_DinnamuS.Conexao
On Error GoTo sdkjskjdk

If Not dDaoIntegrador.bConexaoOK Then
   dDaoIntegrador.AbrirConexaoUniversal True
End If

Set getDao = dDaoIntegrador

Exit Function
sdkjskjdk:
MsgBox Err.Description
End Function


Function ListarFilaEnvio(cStatus As String, nCodigoLoja As Integer) As ADODB.Recordset
On Error GoTo skdjskj


Set ListarFilaEnvio = getDao.GerarResultSet("select ea.ordem,ea.id,ea.data,ea.nomemodulo,ea.idregistro,ea.nomearquivo from Transmissor_Enviar_Arquivos ea inner join Transmissor_Enviar_Arquivos_Transmitir eat on  ea.id=eat.idarquivo   where ea.loja=" & nCodigoLoja & " and ea.status " & IIf(cStatus = "", "is null", "='" & cStatus & "'") & " group by ea.ordem,ea.id,ea.data,ea.nomemodulo,ea.idregistro,ea.nomearquivo order by " & IIf(cStatus = "ENVIADO", " ea.id desc", " ea.ordem"))


Exit Function
skdjskj:
MsgBox Err.Description
End Function


Function ListarFilaEnvio_Destino(nIDArquivo As Long, cStatus As String) As ADODB.Recordset
On Error GoTo skdjskj


Set ListarFilaEnvio_Destino = getDao.GerarResultSet("select eat.id,eat.DataHoraEnviar DataHoraEnviar, l.nome , eat.email,isnull(ea.Status,'TRANSFERIR') status from Transmissor_Enviar_Arquivos ea inner join Transmissor_Enviar_Arquivos_Transmitir eat on  ea.id=eat.idarquivo inner join lojas l on l.codigo=eat.lojadestino where ea.status " & IIf(cStatus = "", "is null", "='" & cStatus & "'") & " and ea.id=" & nIDArquivo & " order by ea.Id")


Exit Function
skdjskj:
MsgBox Err.Description
End Function


Function ListarFilaEnvio_Destino_Log(nIDArquivo_Transmissao As Long) As ADODB.Recordset
On Error GoTo skdjskj


Set ListarFilaEnvio_Destino_Log = getDao.GerarResultSet("select case when isnull(eatl.enviado,0)=1 then 'ENVIADO' ELSE ' *> NAO ENVIADO <*' END SITUACAO, eatl.* from Transmissor_Enviar_Arquivos_Transmitir_Log eatl where eatl.id_Arquivo_transmitido=" & nIDArquivo_Transmissao)


Exit Function
skdjskj:
MsgBox Err.Description
End Function



