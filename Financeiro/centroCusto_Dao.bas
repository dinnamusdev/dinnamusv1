Attribute VB_Name = "Module1"
Private d_DaoCentro As DAO_DinnamuS.conexao

Function CentroCusto_IniciarDao() As Boolean
On Error GoTo kjskfjs

  Set d_DaoCentro = New DAO_DinnamuS.conexao
  
  d_DaoCentro.AbrirConexaoUniversal True


CentroCusto_IniciarDao = True

Exit Function
kjskfjs:
MsgBox Err.Description
End Function
Function CentroCustoIncluir(cCentroCustoIncluir As CentroDeCusto) As Boolean
On Error GoTo sdsjdk

CentroCustoIncluir = d_DaoCentro.ExecutaSQL("insert into apagar_CentroDeCusto (Nome,Loja) values ('" & cCentroCustoIncluir.nome & "'," & cCentroCustoIncluir.LOJA & ")")




Exit Function
sdsjdk:
MsgBox Err.Description
End Function


Function CentroCustoUpdate(cCentroCustoUpdate As CentroDeCusto) As Boolean
On Error GoTo sdsjdk

CentroCustoUpdate = d_DaoCentro.ExecutaSQL("update apagar_CentroDeCusto set Nome='" & cCentroCustoUpdate.nome & "' where Codigo=" & cCentroCustoUpdate.codigo)


Exit Function
sdsjdk:
MsgBox Err.Description
End Function




Function CentroCusto_Excluir(nCodigoCentroCusto As Integer) As Boolean
On Error GoTo sdsjdk

CentroCusto_Excluir = d_DaoCentro.ExecutaSQL("delete apagar_CentroDeCusto where Codigo=" & nCodigoCentroCusto)


Exit Function
sdsjdk:
MsgBox Err.Description
End Function




Function CentroCusto_Consultar(nCodigoLoja As Integer) As ADODB.Recordset
On Error GoTo skdjsjk

Set CentroCusto_Consultar = d_DaoCentro.GerarResultSet("select * from apagar_centrodecusto where loja=" & nCodigoLoja)

Exit Function
skdjsjk:
MsgBox Err.Description
End Function


Function CentroCusto_DaoFechar() As Boolean
On Error GoTo kfjdk

CentroCusto_DaoFechar = d_DaoCentro.FechaConexaoUniversal(, True)

Exit Function
kfjdk:
MsgBox Err.Description
End Function

Function CentroCusto_VerificarPodeExcluir(nCodigoCentroCusto As Integer, nCodigoLoja As Integer) As Boolean
On Error GoTo kfjdk

If d_DaoCentro.GerarResultSet("select 1 from apagar where loja=" & nCodigoLoja & " and CentroDeCusto=" & nCodigoCentroCusto).RecordCount = 0 Then
    CentroCusto_VerificarPodeExcluir = True
End If


Exit Function
kfjdk:
MsgBox Err.Description

End Function


Function CentroCusto_Usuarios(nCodigoLoja As Integer) As ADODB.Recordset
On Error GoTo kfjdk


Set CentroCusto_Usuarios = d_DaoCentro.GerarResultSet("select codigo,nome from usuario where isnull(bloqueio,0)=0 Order by nome")



Exit Function
kfjdk:
MsgBox Err.Description
End Function



Function CentroCusto_AcessoUsuarios(nCodigoCentroDeCusto As Integer) As ADODB.Recordset
On Error GoTo kfjdk


Set CentroCusto_AcessoUsuarios = d_DaoCentro.GerarResultSet("select u.nome Usuario, acp.CodigoUsuario,acp.CodigoCentroDeCusto  from apagar_CentroDeCusto_permissao acp inner join usuario u on u.codigo=acp.CodigoUsuario where CodigoCentroDeCusto=" & nCodigoCentroDeCusto)



Exit Function
kfjdk:
MsgBox Err.Description
End Function


Function CentroCusto_AcessoUsuarios_Incluir(nCodigoCentroDeCusto As Integer, nCodigoUsuario As Integer) As Boolean
On Error GoTo kfjdk


CentroCusto_AcessoUsuarios_Incluir = d_DaoCentro.ExecutaSQL("insert into apagar_CentroDeCusto_permissao (CodigoCentroDeCusto, CodigoUsuario) values (" & nCodigoCentroDeCusto & "," & nCodigoUsuario & ")")


Exit Function
kfjdk:
MsgBox Err.Description
End Function



Function CentroCusto_AcessoUsuarios_Excluir(nCodigoCentroDeCusto As Integer, nCodigoUsuario As Integer) As Boolean
On Error GoTo kfjdk


CentroCusto_AcessoUsuarios_Excluir = d_DaoCentro.ExecutaSQL("delete apagar_CentroDeCusto_permissao where CodigoCentroDeCusto=" & nCodigoCentroDeCusto & " and  CodigoUsuario=" & nCodigoUsuario)


Exit Function
kfjdk:
MsgBox Err.Description
End Function

Function CentroCusto_VerificarAcessoUsuario(nCodigoCentroDeCusto As Integer, nCodigoUsuario As Long) As Boolean
On Error GoTo kdjsjk

If d_DaoCentro.GerarResultSet("select 1 from apagar_CentroDeCusto_permissao where CodigoCentroDeCusto=" & nCodigoCentroDeCusto & " and CodigoUsuario=" & nCodigoUsuario).RecordCount > 0 Then
    CentroCusto_VerificarAcessoUsuario = True
End If

Exit Function
kdjsjk:
MsgBox Err.Description
End Function


Public Function Listar_TabelasSituacaoDuplicatas(Optional bEdicao As Boolean) As ADODB.Recordset
On Error GoTo skdjskj
If bEdicao Then
   Set Listar_TabelasSituacaoDuplicatas = d_DaoCentro.Gerar_ResultSet_Editaval("select * from Apagar_tb_situacao", adOpenStatic, adLockOptimistic)
Else
    Set Listar_TabelasSituacaoDuplicatas = d_DaoCentro.GerarResultSet("select * from Apagar_tb_situacao")
End If

Exit Function
skdjskj:
MsgBox Err.Description
End Function

Public Function Listar_SituacaoDuplicatas(nCodigoDuplicata As Long) As ADODB.Recordset
On Error GoTo skdjskj

Set Listar_SituacaoDuplicatas = d_DaoCentro.GerarResultSet("select asi.id, asi.Data,ats.Nome Situacao from Apagar_situacao asi inner join Apagar_tb_situacao ats on asi.SituacaoDuplicata=ats.Codigo where CodigoDuplicata=" & nCodigoDuplicata)

Exit Function
skdjskj:
MsgBox Err.Description
End Function

Public Function IncluirOcorrenciaDuplicata(nCodigoDuplicata As Long, nCodigoOcorrencia As Integer) As Boolean
On Error GoTo sdjsk

IncluirOcorrenciaDuplicata = d_DaoCentro.ExecutaSQL("insert into apagar_situacao(id,CodigoDuplicata,Data,SituacaoDuplicata) values (" & GerarNovoCodigoTabela(d_DaoCentro.GetObjetoConexao.ConnectionString, "apagar_situacao") & "," & nCodigoDuplicata & ",'" & Format(Date, "mm/dd/yy") & "'," & nCodigoOcorrencia & ")")


Exit Function
sdjsk:
MsgBox Err.Description

End Function


Public Function ExcluirOcorrenciaDuplicata(nIdOcorrenciaDuplicata As Long) As Boolean
On Error GoTo sdjsk

ExcluirOcorrenciaDuplicata = d_DaoCentro.ExecutaSQL("delete from apagar_situacao where id=" & nIdOcorrenciaDuplicata)


Exit Function
sdjsk:
MsgBox Err.Description

End Function



Function ConsultaConta(cConta As String, nLoja As Integer) As String
On Error GoTo skdjskj

Dim cRetorno As String
Dim rstTmp As New ADODB.Recordset

Set rstTmp = d_DaoCentro.GerarResultSet("select * from planodecontas where origem='A' and conta='" & cConta & "' and loja=" & nLoja)
With rstTmp
     If .AbsolutePosition > 0 Then
        cConta = .Fields("descricao").Value
     Else
        cConta = ""
     End If
End With

ConsultaConta = cConta

Exit Function
skdjskj:
MsgBox Err.Description
End Function

