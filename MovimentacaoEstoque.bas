Attribute VB_Name = "ProcedimentosMovEstoque"
Function ExistemFiliais_SQL(nCodigoLoja As Integer) As Boolean
On Error GoTo sdkjsk
Dim cStringSQL As String

cStringSQL = "select count(*) TotalFilial from Filial"

If cnConexaoUniversal.Execute("select count(*) TotalFilial from Filial")!TotalFilial > 0 Then ExistemFiliais_SQL = True


Exit Function
sdkjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "ExistemFiliais_SQL", vbInformation

End Function
Function ExistemFiliais(nCodigoLoja As Integer) As Boolean
On Error GoTo sdkjsdk

Dim bRetorno As Boolean

AbrirConexaoUniversal True

bRetorno = ExistemFiliais_SQL(nCodigoLoja)

FechaConexaoUniversal , True

ExistemFiliais = bRetorno

Exit Function
sdkjsdk:
MsgBox Err.Description

End Function
Function Grava_Movimentacao(meMovimetacaoEstoque As MovimentacaoEstoque, rstItens As ADODB.Recordset) As Boolean
On Error GoTo sdkjskdjsk

Dim bRetornoFuncao As Boolean

If Not InicializaConexao("FILE NAME=cnxdinnamus.cnx") Then Exit Function

bRetornoFuncao = Movimenta_Estoque_Processa_Movimentacao(meMovimetacaoEstoque, rstItens)

TerminaConexao Not bRetornoFuncao

Grava_Movimentacao = bRetornoFuncao

Exit Function
sdkjskdjsk:
MsgBox Err.Description

End Function
Function Movimenta_Estoque_ExcluirItensEmBranco(nCodigoMovimentacao As Double) As Boolean
On Error GoTo jdhdjsj

Dim cStringSQL As String

cStringSQL = "delete from ItensMovEstoque where codigo=" & nCodigoMovimentacao & " and codprod is null"

cnConexaoUniversal.Execute cStringSQL

Movimenta_Estoque_ExcluirItensEmBranco = True
Exit Function
jdhdjsj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Movimenta_Estoque_ExcluirItensEmBranco", vbInformation
End Function

Function Movimenta_Estoque_Processa_Movimentacao(meMovimentacaoEstoque As MovimentacaoEstoque, rstItens As ADODB.Recordset) As Boolean
On Error GoTo kdjskdsjk
 

 
If Not BaixaEstoque("", rstItens, 0, meMovimentacaoEstoque.CodigoTipoMovimentacao, meMovimentacaoEstoque.NomeMovimentacao, _
                 meMovimentacaoEstoque.TipoMovimentacao, meMovimentacaoEstoque.loja, _
                , meMovimentacaoEstoque.codigo, , meMovimentacaoEstoque.Filial, , True) Then Exit Function
 
If Not Movimenta_Estoque_Processa_Movimentacao_Lote(rstItens, meMovimentacaoEstoque.TipoMovimentacao) Then Exit Function

If Not Movimenta_Estoque_Atualiza_Movimentacao(meMovimentacaoEstoque) Then Exit Function

 
  

Movimenta_Estoque_Processa_Movimentacao = True

Exit Function

kdjskdsjk:
MsgBox Err.Description & "-Movimenta_Estoque_Processa_Movimentacao"

End Function
Function Movimenta_Estoque_Processa_Movimentacao_Lote(rstItens As ADODB.Recordset, cTipoMov As String) As Boolean
On Error GoTo kdksjdks

With rstItens
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                  If Not IsNull(!idLote) Then
                    If Not Atendimento_MovimentaEstoque_LoteProduto(!codprod, !idLote, !Quantidade, IIf(cTipoMov = "E", "+", "-")) Then Exit Function
                  End If
                  .MoveNext
        Wend
     End If
End With

Movimenta_Estoque_Processa_Movimentacao_Lote = True

Exit Function
kdksjdks:
MsgBox Err.Description
End Function
Function Movimenta_Estoque_Atualiza_Movimentacao(meMovimentacaoEstoque As MovimentacaoEstoque) As Boolean
On Error GoTo kdjskdsjk

Dim cStringSQL As String

cStringSQL = "update dadosmoviestoque set codmov='" & meMovimentacaoEstoque.CodigoTipoMovimentacao & "',nomemov='" & meMovimentacaoEstoque.NomeMovimentacao & _
                                      "',tipomov='" & meMovimentacaoEstoque.TipoMovimentacao & _
                                      "',data='" & Format(meMovimentacaoEstoque.Data, "MM/DD/YY") & _
                                      "',obs='" & meMovimentacaoEstoque.obs & _
                                      "',feito='S',loja=" & meMovimentacaoEstoque.loja & _
                                      ",Codigofilial=" & meMovimentacaoEstoque.Filial & _
                                      " where codigo=" & meMovimentacaoEstoque.codigo
 
cnConexaoUniversal.Execute cStringSQL

Movimenta_Estoque_Atualiza_Movimentacao = True

Exit Function

kdjskdsjk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Movimenta_Estoque_AtualizaSituacao_Movimentacao ", vbInformation
 

End Function


