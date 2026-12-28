VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "VendaDinnamuS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True

Public Function Iniciar(d_DaoDinnamuS As DAO_DinnamuS.Conexao) As Boolean
On Error GoTo skdfjskj

If Not d_DaoDinnamuS Is Nothing Then
   Set dDaoDinnamuS = d_DaoDinnamuS
End If

If Not eEstoque.Iniciar(dDaoDinnamuS) Then
   MsgBox "Não foi possível iniciar os métodos de gerenciamento de estoque", vbInformation
   Exit Function
End If

Iniciar = True

Exit Function
skdfjskj:
MsgBox Err.Description
End Function

Public Function ProcessarVenda(nCodigoVenda As Long, nFilialVenda As Integer, cTipoDocumento As String, cControleCX As String, nCodCaixa As Integer, nObjetoCaixa As Integer, Optional dDataComissao As Date, Optional bVendaCondicional As Boolean, Optional bVendaSemFormaDePagamento As Boolean, Optional bVendaUnificada As Boolean) As Boolean
On Error GoTo dkfjdskjk

If Not Fecha_Venda_Orcamento(nCodigoVenda, cControleCX) And Not bVendaSemFormaDePagamento Then Exit Function

If Not Efetiva_Itens_Orcamento(nCodigoVenda, bVendaCondicional, IIf(IsNull(rstDadosVenda!codvendedor), 0, rstDadosVenda!codvendedor), rstDadosVenda!Loja, dDataComissao, cTipoDocumento) Then Exit Function

If rstItensDevolvidos.RecordCount > 0 Then
   
   If Not eEstoque.BaixaEstoque(dDaoDinnamuS.GetObjetoConexao.ConnectionString, rstItensVendidos, nCodigoVenda, 12, "Entrado por Troca", "E", rstDadosVenda!Loja, , , , nFilialVenda, True) Then Exit Function
   If Not eEstoque.BaixaEstoque(dDaoDinnamuS.GetObjetoConexao.ConnectionString, rstItensVendidos, nCodigoVenda, 13, "Saida por Troca", "S", rstDadosVenda!Loja, , , , nFilialVenda) Then Exit Function
Else
   
   Dim rstTmp As New ADODB.Recordset
   Set rstTmp = dDaoDinnamuS.GerarResultSet("select * from itensorc where codigo=" & nCodigoVenda & " and estoqueOk is null")
   If rstTmp.RecordCount > 0 Then
      If Not eEstoque.BaixaEstoque(dDaoDinnamuS.GetObjetoConexao.ConnectionString, rstItensVendidos, nCodigoVenda, 2, "Saida por Venda", "S", rstDadosVenda!Loja, , , , nFilialVenda) Then Exit Function
     
      If Not eEstoque.Atendimento_MovimentaEstoque_BaixaEstoqueLote(rstItensVendidos) Then Exit Function
   End If
   
End If

Dim clRetornoSequencia As Collection

Set clRetornoSequencia = GerarSequencia(rstDadosVenda)

With clRetornoSequencia
     If .Count > 0 Then
     
        If Not Atendimento_TransformaCotacaoEmVenda(CDbl(rstDadosVenda!codigo), IIf(IsNull(rstDadosVenda!totalbruto), 0, rstDadosVenda!totalbruto), _
           cControleCX, nCodCaixa, nObjetoCaixa, IIf(IsNull(rstDadosVenda!codvendedor), 0, rstDadosVenda!codvendedor), _
           Left(IIf(IsNull(rstDadosVenda!vendedor), 0, rstDadosVenda!vendedor), 50), IIf(IsNull(rstDadosVenda!codcliente), 0, rstDadosVenda!codcliente), _
           IIf(IsNull(rstDadosVenda!cliente), 0, rstDadosVenda!cliente), IIf(IsNull(rstDadosVenda!desconto), 0, rstDadosVenda!desconto), _
           IIf(IsNull(rstDadosVenda!percdesc), 0, rstDadosVenda!percdesc), IIf(IsNull(rstDadosVenda!totalbruto), 0, rstDadosVenda!totalbruto), _
           nFilialVenda, bVendaCondicional, "", clRetornoSequencia("Valor"), clRetornoSequencia("IndiceSequenciamento"), bVendaUnificada) Then
           
           Exit Function
           
         End If
   
     End If
End With

If Not bVendaSemFormaDePagamento Then
   If Not Atendimento_AtualizaPagtoorc(nCodigoVenda, cControleCX, nObjetoCaixa, nCodCaixa) Then Exit Function
End If

ProcessarVenda = True

Exit Function
dkfjdskjk:
MsgBox Err.Description

End Function
