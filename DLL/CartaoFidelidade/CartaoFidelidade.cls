VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "CartaoFidelidade"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"

Function ConsultarCliente(nCodigoLoja As Integer, cCodUsuario As String, cTipoUsuario As String, cNomeFormCartaoFidelidade As String, Optional cCodigoCartaoConsultarAuto As String) As Collection
On Error GoTo kdjskdj

cCodigoCartaoFidelidadeConsultar = cCodigoCartaoConsultarAuto
cNomeFormCartao = cNomeFormCartaoFidelidade
CodUsuario = cCodUsuario
vTipoUsuario = cTipoUsuario
nLoja = nCodigoLoja
frmConsultarPontuacao.Show 1

Set ConsultarCliente = clRetornoCartaoFidelidade


Exit Function
kdjskdj:
MsgBox Err.Description
End Function

Function set_clRetornoConsultar(clCliente As Collection) As Boolean
On Error GoTo skdjskj

Set clRetornoCartaoFidelidade = clCliente

set_clRetornoConsultar = True

Exit Function
skdjskj:
MsgBox Err.Description

End Function

Function CalcularPontuacao(nCodigoVenda As Double) As Currency
On Error GoTo sdjskjk

Dim cmd As New ADODB.Command

cmd.ActiveConnection = getDAO.GetObjetoConexao

cmd.CommandText = "CalcularPontuacao"
cmd.CommandType = adCmdStoredProc
'cmd.NamedParameters = True
cmd.Parameters.Append cmd.CreateParameter("CodigoVenda", adBigInt, adParamInput, , nCodigoVenda)
cmd.Parameters.Append cmd.CreateParameter("ValorPontuacao", adCurrency, adParamOutput, , 0)
cmd.Execute

If IsNull(cmd("ValorPontuacao").Value) Then
    CalcularPontuacao = 0
Else
    CalcularPontuacao = cmd("ValorPontuacao").Value
End If


Exit Function
sdjskjk:
MsgBox Err.Description
End Function
Function RealizarResgate(daoConexao As DAO_DinnamuS.Conexao, nChaveUnica As Double, nValorResgate As String, nCaixa As Integer, nUsuarioAutorizou As Integer) As Boolean
On Error GoTo kjsdkj
Dim bRetorno As Boolean

RealizarResgate = RealizarResgate_Acao(daoConexao, nChaveUnica, nValorResgate, nCaixa, nUsuarioAutorizou)

Exit Function
kjsdkj:
MsgBox Err.Description
End Function
Private Function RealizarResgate_Acao(daoConexao As DAO_DinnamuS.Conexao, nChaveUnica As Double, nValorResgate As String, nCaixa As Integer, nUsuarioAutorizou As Integer) As Boolean
On Error GoTo kjsdkj

Dim cStringSQL As String

cStringSQL = "insert into clientes_cartao_resgate(id,cliente,data,valor,caixa,autorizado) values " & _
"(" & GerarNovoCodigoTabela(daoConexao.GetObjetoConexao, "clientes_cartao_resgate") & "," & nChaveUnica & ",'" & Format(Date, "mm/dd/yy") & "'," & Replace(nValorResgate, ",", ".") & "," & nCaixa & "," & nUsuarioAutorizou & ")"

If Not daoConexao.ExecutaSQL(cStringSQL) Then Exit Function

cStringSQL = "update clientes set pontuacao=isnull(pontuacao,0) - " & Replace(nValorResgate, ",", ".") & " where idunico=" & nChaveUnica

If Not daoConexao.ExecutaSQL(cStringSQL) Then Exit Function

RealizarResgate_Acao = True

Exit Function
kjsdkj:
MsgBox Err.Description
End Function

Function AcumularVenda(daoConexao As DAO_DinnamuS.Conexao, nValor As Currency, nIdunico As Double) As Boolean
On Error GoTo dkjskjdk

Dim cStringSQL As String

cStringSQL = "update clientes set pontuacao=isnull(pontuacao,0) + " & Replace(nValor, ",", ".") & " where idunico=" & nIdunico

AcumularVenda = daoConexao.ExecutaSQL(cStringSQL)

Exit Function
dkjskjdk:
MsgBox Err.Description

End Function

