Attribute VB_Name = "Module1"
Public dDao As New DAO_DinnamuS.Conexao

Public Function CNX_Iniciar() As Boolean
On Error GoTo skdjskd

CNX_Iniciar = dDao.AbrirConexaoUniversal(True)

Exit Function
skdjskd:
MsgBox Err.Description
End Function


Public Function ListarSchema(cNomeSchema As String, Optional cIdtagPai As String, Optional cIdtag As String) As ADODB.Recordset
On Error GoTo skdjskd

Dim rstTmp As New ADODB.Recordset
Dim cSQL As String

cSQL = "select estrutura.*  from NFE_schemas_xml_estrutura estrutura INNER JOIN " & _
                      " NFE_schemas_xml schemas ON estrutura.IdLayout = schemas.IdLayOut where schemas.nomeLayout='" & cNomeSchema & "'" & IIf(Len(Trim(cIdtagPai)) > 0, " and estrutura.IdTagPai='" & cIdtagPai & "'", "") & IIf(Len(Trim(cIdtag)) > 0, " and estrutura.IdTag='" & cIdtag & "'", "") & _
                      IIf(cIdtag = "" And cIdtagPai = "", "and estrutura.idTagPai is null", "") & _
                      " order by cast(estrutura.id as float)"
                      
Set rstTmp = dDao.GerarResultSet(cSQL)

Set ListarSchema = rstTmp

Exit Function
skdjskd:
MsgBox Err.Description

End Function



Public Function ListarSchema_Parametros(cNomeSchema As String, cIdtag As String) As ADODB.Recordset
On Error GoTo skdjskd

Dim rstTmp As New ADODB.Recordset
Dim cSQL As String

cSQL = "select parametros.*  from NFE_schemas_xml schemas " & _
                      " INNER JOIN nfe_schemas_xml_estrutura_parametros parametros on parametros.idLayout=schemas.idlayout " & _
                      " where schemas.nomeLayout='" & cNomeSchema & "' and parametros.IdTag='" & cIdtag & "'" & _
                      " order by parametros.id"
                                            
Set rstTmp = dDao.GerarResultSet(cSQL)

Set ListarSchema_Parametros = rstTmp

Exit Function
skdjskd:
MsgBox Err.Description

End Function


Public Function ListarDadosSchema(cNomeSchema As String) As ADODB.Recordset
On Error GoTo skdjskd

Dim rstTmp As New ADODB.Recordset
Dim cSQL As String

cSQL = "select schemas.*  from NFE_schemas_xml schemas where isnull(ativo,0)=1 " & _
                      IIf(cNomeSchema <> "", " and schemas.nomeLayout='" & cNomeSchema & "'", "")
                                            
Set rstTmp = dDao.GerarResultSet(cSQL)

Set ListarDadosSchema = rstTmp

Exit Function
skdjskd:
MsgBox Err.Description

End Function


