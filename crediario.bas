Attribute VB_Name = "MetodosDeVendaECrediario"
Private Atendimento_CancelarCotacao_cMensagemErro As String
Public dDaoDinnamusGeral As DAO_DinnamuS.conexao
Public Enum TipoCancelamento
    '0-Ext.Definitivo / 1-Ext.Reaprov. / 2 - Cancelamento de Cotacao Gravada / 3 - Cancelamento de Cotacao em Aberto
       ExtornoDefinitivo = 0
       ExtornoReaproveitamento = 1
       CancelamentoCotacaoGravada = 2
       CancelamentoCotacaoEmAberto = 3
End Enum

Function AtualizaSituacaoDuplicata(nCodigoDuplicata As Double, nDoc As String, cDigito As String, _
                                   dDataPagamento As Date, nValorPago As Currency, nJuros As Currency, _
                                   nValorComJuros As Currency, nValorSemJuros As Currency, nSaldoRestante As Currency, _
                                   dDataPagamentoRestante As Date, dVencimento As Date, cIdRecebimento As String, Optional nDesconto As Currency, Optional bRenegociacao As Boolean) As Boolean
On Error GoTo dfdsdksl

Dim cStringSQL As String

cStringSQL = "insert into baixarec " & _
"(chaveunica,codigo,titulo,digito,datapagamento,valorpago,valorjuros,valorcomjuros,valorsemjuros,vencimento,idrecebimento,desconto) values " & _
"(" & GerarNovoCodigoTabela(cnConexaoUniversal.ConnectionString, "baixarec") & "," & nCodigoDuplicata & ",'" & nDoc & "','" & cDigito & "','" & Format(dDataPagamento, "mm/dd/yy") & "'," & _
Replace(CStr(nValorPago), ",", ".") & "," & Replace(CStr(nJuros), ",", ".") & "," & _
Replace(CStr(nValorComJuros), ",", ".") & "," & Replace(CStr(nValorSemJuros), ",", ".") & ",'" & Format(dVencimento, "mm/dd/yy") & "','" & cIdRecebimento & "'," & Replace(CStr(nDesconto), ",", ".") & ")"

cnConexaoUniversal.Execute cStringSQL

cStringSQL = "update areceber set situacao='" & IIf(bRenegociacao, "R", IIf(nSaldoRestante > 0, "A", "Q")) & "',valorrestante=" & Replace(CStr(nSaldoRestante), ",", ".") & ",dataresto='" & Format(dDataPagamentoRestante, "mm/dd/yy") & "' where codigo=" & nCodigoDuplicata & " and digito='" & cDigito & "'"

cnConexaoUniversal.Execute cStringSQL
        
AtualizaSituacaoDuplicata = True

Exit Function
dfdsdksl:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "AtualizaSituacaoDuplicata", vbInformation


End Function
Function Atendimento_InserirDuplicataAReceber(dupDuplicataAReceber As DuplicatasApagar) As Boolean
On Error GoTo ksjaskajk

Dim cStringSQL As String


cStringSQL = "insert into areceber(codigo,titulo,digito,loja,codcliente,nome,juros,incidencia,tipojuros,emissao,vencimento,situacao,valorrestante,dataresto,CodigoOrc_BaixaMultipla) values (" & GerarNovoCodigoTabela(cnConexaoUniversal.ConnectionString, "areceber") & "," & _
            "'" & dupDuplicataAReceber.TITULO & "','" & dupDuplicataAReceber.Digito & _
            "'," & dupDuplicataAReceber.loja & ",'" & dupDuplicataAReceber.CodCliente & _
            "','" & dupDuplicataAReceber.nome & "'," & dupDuplicataAReceber.juros & _
            "," & dupDuplicataAReceber.Incidencia & "," & dupDuplicataAReceber.TipoJuros & _
            ",'" & Format(dupDuplicataAReceber.emissao, "mm/dd/yy") & "','" & _
            Format(dupDuplicataAReceber.vencimento, "mm/dd/yy") & "','" & dupDuplicataAReceber.Situacao & _
            "'," & Replace(CStr(dupDuplicataAReceber.Valorrestante), ",", ".") & ",'" & Format(dupDuplicataAReceber.DataResto, "mm/dd/yy") & "'," & dupDuplicataAReceber.CodigoOrc_BaixaMultipla & ")"

cnConexaoUniversal.Execute cStringSQL

Atendimento_InserirDuplicataAReceber = True

Exit Function
ksjaskajk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_InserirDuplicataAReceber", vbInformation
End Function

Function ObtemIDBaixaRec(cIdRecebimento As String) As String
On Error GoTo djsdkjsk

Dim cStringSQL As String

cStringSQL = "select chaveunica from baixarec where idrecebimento='" & cIdRecebimento & "'"

ObtemIDBaixaRec = cnConexaoUniversal.Execute(cStringSQL)!ChaveUnica

Exit Function
djsdkjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "ObtemIDBaixaRec", vbInformation

End Function

Function Cria_Dadosorc_Recebimento_Crediario(nCodigoOrcamento As Double, nCodCaixa As Integer, nObjetoCaixa As Integer, cControleCX As String, cNumeroDOC_Parcela As String, nFilial As Integer, nDescontoDuplicata As Currency, Optional cTipoNota As String, Optional nCodigoRevendedor As Double) As Boolean
 On Error GoTo dkjsdkjs
    
Dim cStringSQL As String

cStringSQL = "update dadosorc set feito='S',recebido='" & IIf(Len(Trim(cTipoNota)) = 0, "R", "F") & "',codcaixa=" & nCodCaixa & ",objetocaixa=" & nObjetoCaixa & ",controlecx='" & cControleCX & "', innomeorc='" & cNumeroDOC_Parcela & "-R',filial=" & nFilial & " , desconto=" & Replace(Str(nDescontoDuplicata), ",", ".") & IIf(nCodigoRevendedor > 0, ",codvendedor ='" & nCodigoRevendedor & "'", "") & " where codigo=" & nCodigoOrcamento

cnConexaoUniversal.Execute cStringSQL

cStringSQL = "update pagtoorc set controlecx='" & cControleCX & "',codcaixa=" & nCodCaixa & ",objetocaixa=" & nObjetoCaixa & " where codigo=" & nCodigoOrcamento

cnConexaoUniversal.Execute cStringSQL

Cria_Dadosorc_Recebimento_Crediario = True

Exit Function
dkjsdkjs:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Cria_Dadosorc_Recebimento_Crediario ", vbInformation


End Function



Function Atendimento_Estorno(nCodigoVenda As Double, nLoja As Integer, rstData1 As ADODB.Recordset, rstItensADevolver As ADODB.Recordset, Optional nFilial As Integer, Optional bReAproveitamentoDeItens As Boolean, Optional cMotivo As String, Optional bGravarDadosCotacao As Boolean, Optional nValor As Currency, Optional nVendedor As Double, Optional nSequencia As Double, Optional cCodigoUnificacao As String) As Boolean
On Error GoTo djfkdjk

 Dim nCodigoMovEstoque As Double
 Dim nCodigoMovEstorno  As Double
 Dim nCodigoMovEstorno_Cambio  As Double
 Dim nCodprodMov As Double
 Dim nQuantMov As Currency
 
 
If bReAproveitamentoDeItens Then
   If Not TransformaVendaEmCotacao(nCodigoVenda) Then Exit Function
End If
 
     
 nCodigoMovEstoque = Atendimento_CriaDetalheMovimentacao(11, nCodigoVenda, nLoja, , , nFilial)
 If nCodigoMovEstoque = 0 Then Exit Function

If rstItensADevolver.State = 1 Then
    If rstItensADevolver.RecordCount > 0 Then
        nCodigoMovEstorno = Atendimento_CriaDetalheMovimentacao(14, nCodigoVenda, nLoja, , , nFilial)
         If nCodigoMovEstorno = 0 Then Exit Function
    End If
End If
 If ProdutoCambioNotaVenda_SQL(nCodigoVenda) Then
      nCodigoMovEstorno_Cambio = Atendimento_CriaDetalheMovimentacao(4, nCodigoVenda, nLoja, , , nFilial)
      If nCodigoMovEstorno_Cambio = 0 Then Exit Function
 End If
 With rstData1
     If .RecordCount > 0 Then
        .MoveFirst
         While Not .EOF
             nQuantMov = !Quantidade
             nCodprodMov = !codprod
             nCodProd = !codprod
             cDescricao = !descricao
             nQuant = !Quantidade
             nPreco = !Preco
             nTotal = !Total
             cCodCor = !codcor
             CCodTam = !codtam
             cNomeCor = !nomecor
             cUnidade = !Unidade
             
                'If !Total > 0 Then
                   
                   
                   
                   If Not Atendimento_RegistraItensMovEstoque(nCodigoMovEstoque, nCodprodMov, 11, _
                                                          "Entrada por Estorno", "E", date, CCur(nQuant), nLoja, , , , , nFilial) Then Exit Function
                   
                   
                   If nFilial > 0 Then
                      If Not Atendimento_BaixaEstoque_Filial(nCodprodMov, nQuantMov, "E", nFilial, nLoja) Then Exit Function
                   End If
                   
                   If Not Atendimento_BaixaEstoque(nCodprodMov, nQuantMov, "E") Then Exit Function
                   
                'Else 'Extorno de operação de câmbio
                '   If Not Atendimento_BaixaEstoque_Filial(nCodprodMov, nQuantMov, "S", nFilial, nLoja) Then Exit Function
                '
                '   If Not Atendimento_BaixaEstoque(nCodprodMov, nQuantMov, "S") Then Exit Function
                '
                '   If Not Atendimento_RegistraItensMovEstoque(nCodigoMovEstorno_Cambio, nCodprodMov, 4, _
                '                                          "Ajuste de Saída(Extorno-Câmbio)", "S", date, CCur(nQuant), nLoja) Then Exit Function
                'End If
              
             
             
             If Not IsNull(!idLote) Then _
                If Not Atendimento_MovimentaEstoque_LoteProduto(nCodprodMov, !idLote, nQuantMov, "+") Then Exit Function
              
             .MoveNext
         Wend
     End If
 End With
' Em caso de extorno do trocas
If rstItensADevolver.State = 1 Then
 With rstItensADevolver
      If .RecordCount > 0 Then
         .MoveFirst
        While Not .EOF
                   nQuantMov = !Quantidade
                   nCodprodMov = !codprod
                   nCodProd = !codprod
                   cDescricao = !descricao
                   nQuant = !Quantidade
                   nPreco = !Preco
                   nTotal = !Total
                   cCodCor = !codcor
                   CCodTam = !codtam
                   cNomeCor = !nomecor
                   cUnidade = !Unidade
                                      
                   
                   If Not Atendimento_RegistraItensMovEstoque(nCodigoMovEstorno, nCodprodMov, 14, _
                                                          "Estorno de Troca", "S", date, CCur(nQuant), nLoja, , , , , nFilial) Then Exit Function
                   
                   
                   If Not Atendimento_BaixaEstoque(CDbl(nCodprodMov), CCur(nQuant), "S") Then Exit Function
                    
                   If nFilial > 0 Then If Not Atendimento_BaixaEstoque_Filial(CDbl(nCodprodMov), CCur(nQuant), "S", nFilial, nLoja) Then Exit Function
                       
                    
                   
                    
                 .MoveNext
         Wend
     End If
End With
End If

If Not Atendimento_ExcluirCrediario(nCodigoVenda, nLoja, , cCodigoUnificacao) Then
   Exit Function
End If
  

If Not Atendimento_ExcluirCaixa(nCodigoVenda, nLoja) Then
   Exit Function
End If

If Not Atendimento_ExcluirCheques(nCodigoVenda, nLoja, , cCodigoUnificacao) Then
   Exit Function
End If

If Not Atendimento_ExcluirVendaCartao(nCodigoVenda, nLoja, , cCodigoUnificacao) Then
   Exit Function
End If

If Not Atendimento_CancelarCotacao(nCodigoVenda, IIf(bReAproveitamentoDeItens, TipoCancelamento.ExtornoReaproveitamento, TipoCancelamento.ExtornoDefinitivo), CDbl(nUsuarioAutorizador), cMotivo, date, Time, nValor, nVendedor, bGravarDadosCotacao, , , Not bReAproveitamentoDeItens, nSequencia) Then Exit Function

If Not Atendimento_ExcluirDadosorc_MeiaNota(nCodigoVenda) Then Exit Function



If Not bReAproveitamentoDeItens Then If Not Atendimento_ExcluirDadosorc(nCodigoVenda) Then Exit Function
 
Atendimento_Estorno = True




Exit Function
djfkdjk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_Estorno", vbInformation

End Function
Function Atendimento_ExcluirDadosorc_MeiaNota(nCodigoVenda As Double) As Boolean
On Error GoTo skfjskdjsk

Dim cStringSQL As String

cStringSQL = "DELETE FROM DADOSORC WHERE CODIGOCOTACAO in (select CODIGOCOTACAO from dadosorc where codigo =" & nCodigoVenda & " and recebido='G')"

cnConexaoUniversal.Execute cStringSQL

Atendimento_ExcluirDadosorc_MeiaNota = True

Exit Function
skfjskdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_ExcluirDadosorc", vbInformation

End Function


Function Atendimento_ExcluirDadosorc(nCodigoVenda As Double) As Boolean
On Error GoTo skfjskdjsk

Dim cStringSQL As String

cStringSQL = "DELETE FROM DADOSORC WHERE CODIGO=" & nCodigoVenda

cnConexaoUniversal.Execute cStringSQL

Atendimento_ExcluirDadosorc = True

Exit Function
skfjskdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_ExcluirDadosorc", vbInformation

End Function

Function Atendimento_ExcluirVendaCartao(nCodigoVenda As Double, nLoja As Integer, Optional cCodigoRecebimentoOs As String, Optional cCodigoUnificacao As String) As Boolean
On Error GoTo skfjskdjsk

Dim cStringSQL As String
'100000011

If Len(Trim(cCodigoUnificacao)) > 0 Then
   cCodigoRecebimentoOs = cCodigoUnificacao
End If
cStringSQL = "DELETE FROM VENDASCARTAO WHERE DOC='" & IIf(Len(Trim(cCodigoRecebimentoOs)) = 0, nCodigoVenda, cCodigoRecebimentoOs) & "' and loja in (" & RetornarCodigoLojasDaRede(nLoja, cnConexaoUniversal.ConnectionString) & ")"

cnConexaoUniversal.Execute cStringSQL

Atendimento_ExcluirVendaCartao = True

Exit Function
skfjskdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_ExcluirVendaCartao", vbInformation

End Function

Function Atendimento_ExcluirCheques(nCodigoVenda As Double, nLoja As Integer, Optional cCodigoRecebimentoOs As String, Optional cCodigoUnificacao As String) As Boolean
On Error GoTo skfjskdjsk

Dim cStringSQL As String

If Len(Trim(cCodigoUnificacao)) > 0 Then
    cCodigoRecebimentoOs = cCodigoUnificacao
    cStringSQL = "delete from cheques where orc='" & IIf(Len(Trim(cCodigoRecebimentoOs)) = 0, nCodigoVenda, cCodigoRecebimentoOs) & "' and loja in (" & RetornarCodigoLojasDaRede(nLoja, cnConexaoUniversal.ConnectionString) & ")"
Else
    cStringSQL = "delete from cheques where numero='" & IIf(Len(Trim(cCodigoRecebimentoOs)) = 0, nCodigoVenda, cCodigoRecebimentoOs) & "' and loja in (" & RetornarCodigoLojasDaRede(nLoja, cnConexaoUniversal.ConnectionString) & ")"
End If


cnConexaoUniversal.Execute cStringSQL

Atendimento_ExcluirCheques = True

Exit Function
skfjskdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_ExcluirCheques", vbInformation

End Function

Function Atendimento_ExcluirCaixa(nCodigoVenda As Double, nLoja As Integer, Optional cCodigoRecebimentoOs As String, Optional cContaCondicional As String) As Boolean
On Error GoTo skfjskdjsk

Dim cStringSQL As String

cStringSQL = "update CAIXA set descricao='Exclusão' where codigoorc='" & IIf(Len(Trim(cCodigoRecebimentoOs)) = 0, nCodigoVenda, cCodigoRecebimentoOs) & "' and loja in (" & RetornarCodigoLojasDaRede(nLoja, cnConexaoUniversal.ConnectionString) & ")" & _
IIf(Len(Trim(cContaCondicional)) > 0, " and conta='" & cContaCondicional & "'", "")

cnConexaoUniversal.Execute cStringSQL


cStringSQL = "DELETE FROM CAIXA where codigoorc='" & IIf(Len(Trim(cCodigoRecebimentoOs)) = 0, nCodigoVenda, cCodigoRecebimentoOs) & "' and loja in (" & RetornarCodigoLojasDaRede(nLoja, cnConexaoUniversal.ConnectionString) & ")" & _
IIf(Len(Trim(cContaCondicional)) > 0, " and conta='" & cContaCondicional & "'", "")

cnConexaoUniversal.Execute cStringSQL

Atendimento_ExcluirCaixa = True

Exit Function
skfjskdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_ExcluirCaixa", vbInformation

End Function
Function Atendimento_Excluir_PagtoOrc(nIdPagtoorc As Double, cControlePagtoorc As String, nCodigoNota As String) As Boolean
On Error GoTo skfjskdjsk

Dim cStringSQL As String

cStringSQL = "delete from pagtoorc where idunico =" & nIdPagtoorc

cnConexaoUniversal.Execute cStringSQL

cStringSQL = "delete from parcorc where codigo=" & nCodigoNota & " and controle='" & cControlePagtoorc & "'"

cnConexaoUniversal.Execute cStringSQL

Atendimento_Excluir_PagtoOrc = True

Exit Function
skfjskdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_Excluir_PagtoOrc", vbInformation

End Function

Function Atendimento_ExcluirCrediario(nCodigoVenda As Double, nLoja As Integer, Optional cCodigoRecebimentoOs As String, Optional cCodigoUnificacao As String) As Boolean
On Error GoTo sdjskdsk

Dim cStringSQL As String

If Len(Trim(cCodigoUnificacao)) > 0 Then
    cCodigoRecebimentoOs = cCodigoUnificacao
    cStringSQL = "delete from areceber where titulo='" & IIf(Len(Trim(cCodigoRecebimentoOs)) = 0, nCodigoVenda, cCodigoRecebimentoOs) & "' and loja in (" & RetornarCodigoLojasDaRede(nLoja, cnConexaoUniversal.ConnectionString) & ")"
Else
    cStringSQL = "delete from areceber where titulo='" & IIf(Len(Trim(cCodigoRecebimentoOs)) = 0, nCodigoVenda, cCodigoRecebimentoOs) & "' and loja in (" & RetornarCodigoLojasDaRede(nLoja, cnConexaoUniversal.ConnectionString) & ")"
End If

cStringSQL = "delete from areceber where titulo='" & IIf(Len(Trim(cCodigoRecebimentoOs)) = 0, nCodigoVenda, cCodigoRecebimentoOs) & "' and loja in (" & RetornarCodigoLojasDaRede(nLoja, cnConexaoUniversal.ConnectionString) & ")"

cnConexaoUniversal.Execute cStringSQL

Atendimento_ExcluirCrediario = True

Exit Function
sdjskdsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_ExcluirCrediario", vbInformation

End Function

Function Atendimento_TransformaCotacaoEmVenda(nCodigoCotacao As Double, nValorCotacao As Currency, cControleCX As String, _
                                             nCodCaixa As Integer, nObjetoCaixa As Integer, nCodigoVendedor As Double, _
                                             cNomeVendedor As String, nCodigoCliente As String, cNomeCliente As String, _
                                             cDesconto As String, cPercDesconto As String, cTotalBruto As String, _
                                             Optional nFilial As Integer, Optional bVendaCondicional As Boolean, _
                                             Optional cCupomFiscal As String, Optional nSequencialCotacao As Double, _
                                             Optional nIndiceSequenciamento As Double, Optional nValorFracao As Currency, _
                                             Optional nValorDinheiro As Currency, Optional nValorTroco As Currency, _
                                             Optional nValorPontuacao As Currency, Optional nValorPontuacaoAtual As Currency, _
                                             Optional nValorResgate As Currency, Optional cCodigoCartaoFidelidade As String, _
                                             Optional cNumeroComanda As String, Optional cCFOP As String, Optional cTipoDocumento As String, _
                                             Optional nDescontoAtacado As Currency) As Boolean
On Error GoTo dkjdjkfdk

Dim cStringSQL As String
 
cnConexaoUniversal.Execute "update dadosorc set controlecx='" & cControleCX & "', codcaixa=" & nCodCaixa & ",objetocaixa=" & nObjetoCaixa & ", valor=" & Replace(nValorCotacao, ",", ".") & " where controlecx is null and codigo=" & nCodigoCotacao

cStringSQL = "update dadosorc set " & IIf(nSequencialCotacao > 0, " codigocotacao= " & nSequencialCotacao & ",", "") & IIf(nIndiceSequenciamento > 0, " codigoorcamento= " & nIndiceSequenciamento & ",", "") & " recebido='" & IIf(cTipoDocumento = "OUTRAS OP", "O", "S") & "', feito='S',  " & _
                            " valor=" & Replace(nValorCotacao, ",", ".") & _
                            ",codcliente='" & nCodigoCliente & "',cliente='" & Left(cNomeCliente, 100) & "',desconto=" & Replace(IIf(Len(Trim(cDesconto)) = 0, "0", cDesconto), ",", ".") & ",percdesc=" & Replace(IIf(Len(Trim(cPercDesconto)) = 0, "0", cPercDesconto), ",", ".") & _
                            ",codvendedor ='" & nCodigoVendedor & "',nota_cfop='" & cCFOP & "',vendedor='" & cNomeVendedor & "',totalbruto=" & Replace(cTotalBruto, ",", ".") & ",filial=" & nFilial & ",VendaCondicional=" & IIf(bVendaCondicional, 1, 0) & ",fracao=" & Replace(nValorFracao, ",", ".") & _
                            ",dinheiro=" & Replace(nValorDinheiro, ",", ".") & ",troco=" & _
                            Replace(nValorTroco, ",", ".") & ",pontuacaovenda=" & _
                            Replace(nValorPontuacao, ",", ".") & ",pontuacaoatual=" & _
                            Replace(nValorPontuacaoAtual, ",", ".") & ",pontuacaoresgate=" & _
                            Replace(nValorResgate, ",", ".") & ",codigocartaofidelidade='" & _
                            cCodigoCartaoFidelidade & "',numerocomanda='" & cNumeroComanda & _
                            "', descatacado=" & Replace(nDescontoAtacado, ",", ".") & _
                            " where codigo =" & nCodigoCotacao
 
 
 
 
 
cnConexaoUniversal.Execute cStringSQL
 
Atendimento_TransformaCotacaoEmVenda = True

Exit Function

dkjdjkfdk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_TransformaCotacaoEmVenda", vbInformation
 


End Function
Function Atendimento_AtualizaPagtoorc(nCodigoVenda As Double, cControleCx_Pagto As String, nObjetoCaixa_Pagto As Integer, nCodCaixa_pagto As Integer) As Boolean
On Error GoTo dkjdjkfdk
       
Dim rstTmp As New ADODB.Recordset
Dim cStringSQL As String
Dim bEstoqueOK As Boolean

cStringSQL = "update pagtoorc set Condicional_Marcado_Exclusao =0, controlecx='" & cControleCx_Pagto & "',codcaixa=" & nCodCaixa_pagto & ",objetocaixa=" & nObjetoCaixa_Pagto & "where controlecx is null and codigo =" & nCodigoVenda
 
cnConexaoUniversal.Execute cStringSQL

Set rstTmp = cnConexaoUniversal.Execute("select idunico,situacaoencomenda,estoqueOk from itensorc where codigo=" & nCodigoVenda)
With rstTmp
    If .AbsolutePosition > 0 Then
        While Not .EOF
            If IsNull(.Fields("situacaoencomenda")) Then
               bEstoqueOK = True
            Else
                If .Fields("situacaoencomenda") = "ENTREGA" And IsNull(.Fields("estoqueOk")) Then
                   bEstoqueOK = True
                Else
                   bEstoqueOK = False
                End If
            End If
            If bEstoqueOK Then
                cStringSQL = "update itensorc set EstoqueOK=1 where codigo=" & nCodigoVenda & " and (EstoqueOK is null or EstoqueOK=0) and idunico=" & rstTmp.Fields("idunico")
                cnConexaoUniversal.Execute cStringSQL
            End If
            .MoveNext
        Wend
    End If
End With

Atendimento_AtualizaPagtoorc = True

Exit Function

dkjdjkfdk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_AtualizaPagtoorc", vbInformation
  


End Function

Function Atendimento_RegistraOcorrenciaCaixa(cDescricao As String, cTipo As String, cConta As String, _
                                    cInicio As String, dData As Date, nLoja As Integer, _
                                    nValor As Currency, cCodigoOrc As String, nCodCaixa As Integer, _
                                     cObjetoCaixa As String, cControleCX As String, Optional cNumeroDup As String, Optional cNumeroParcDup As String) As Boolean
On Error GoTo dfkjdkj


Dim cStringSQL As String
cStringSQL = "insert into caixa ( codigo,descricao,tipo,conta,inicio,data,loja,valor,codigoorc,codcaixa,objetocaixa,controlecx,numero_duplicata,parcela_duplicata) values " & _
"(" & GerarNovoCodigoTabela(cnConexaoUniversal.ConnectionString, "caixa") & ",'" & cDescricao & "','" & cTipo & "','" & cConta & "','" & cInicio & "','" & Format(dData, "mm/dd/yy") & "'," & nLoja & "," & Replace(CStr(nValor), ",", ".") & " ,'" & cCodigoOrc & "'," & nCodCaixa & "," & cObjetoCaixa & ",'" & cControleCX & "','" & cNumeroDup & "','" & cNumeroParcDup & "' )"

cnConexaoUniversal.Execute cStringSQL

Atendimento_RegistraOcorrenciaCaixa = True


Exit Function
dfkjdkj:

MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_RegistraOcorreciaCaixa", vbInformation


End Function
Function Atendimento_Exluir_Registro_Caixa_OS(cCodigoRecebimentoOs As String, nLojas As Integer) As Boolean
On Error GoTo dkfjdkfjd

 
If Not Atendimento_ExcluirCaixa(0, nLojas, cCodigoRecebimentoOs) Then
   Exit Function
End If

If Not Atendimento_ExcluirCheques(0, nLojas, cCodigoRecebimentoOs) Then
   Exit Function
End If

    If Not Atendimento_ExcluirCrediario(0, nLojas, cCodigoRecebimentoOs) Then
   Exit Function
End If

If Not Atendimento_ExcluirVendaCartao(0, nLojas, cCodigoRecebimentoOs) Then
   Exit Function
End If

Atendimento_Exluir_Registro_Caixa_OS = True


Exit Function
dkfjdkfjd:

End Function
Function Atendimento_RegistraCheque(cNumeroVenda As String, cOrc As String, cParcela As String, dDepositar As Date, dEmissao As Date, _
                                    nValor As Currency, cBanco As String, cConta As String, cAgencia1 As String, cNumeroCheque As String, _
                                    cCodSituacao As String, cSituacao As String, dDataMov As Date, nLoja As Integer, cCodCliente As String, _
                                    cCPFCliente As String, cNomeCliente As String, cTitular As String, cCPFtitular As String, Optional nChaveIdPadrao As Double, Optional nCodTitular As String) As Boolean

On Error GoTo dsdjskdks


Dim cStringSQL As String
Dim nChaveId As Double
If nChaveIdPadrao > 0 Then
    nChaveId = nChaveIdPadrao
Else
    nChaveId = GerarNovoCodigoTabela(cnConexaoUniversal.ConnectionString, "cheques")
End If

cStringSQL = "insert into cheques (chaveid,numero,orc,parcela,depositar,emissao,valor,banco,conta,agencia1,numerocheque, " & _
                                   "codsituacao,situacao,datamov,loja,codcliente,cpfcliente,nomecliente,titular,cpftitular,codtitular) values (" & nChaveId & " , " & _
                                   "'" & cNumeroVenda & "','" & cOrc & "','" & cParcela & "','" & Format(dDepositar, "mm/dd/yy") & "','" & _
                                   Format(dEmissao, "mm/dd/yy") & "'," & Replace(nValor, ",", ".") & ",'" & cBanco & "','" & cConta & "','" & cAgencia1 & "'," & _
                                   "'" & cNumeroCheque & "','" & cCodSituacao & "','" & cSituacao & "','" & Format(dDataMov, "mm/dd/yy") & "'," & nLoja & "," & _
                                   "'" & cCodCliente & "','" & cCPFCliente & "','" & cNomeCliente & "','" & cTitular & "','" & cCPFtitular & "'," & IIf(Trim(nCodTitular) = "", 0, nCodTitular) & ")"

cnConexaoUniversal.Execute cStringSQL
                                   
Atendimento_RegistraCheque = True
             
Exit Function
dsdjskdks:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_RegistraCheque", vbInformation
End Function
Function Atendimento_RegistraOcorrenciaInicialCheque(nNumero As Double, cCodSituacao As String, cNomeSituacao As String, dData As Date, nValor As Currency) As Boolean
On Error GoTo sdaksdjaks

Dim cStringSQL As String

cStringSQL = "insert into MoviSituCh (chaveunica,num,codsituacao1,nomesituacao,data,valor) values (" & GerarNovoCodigoTabela(cnConexaoUniversal.ConnectionString, "MoviSituCh") & "," & nNumero & ",'" & cCodSituacao & "','" & cNomeSituacao & "','" & Format(dData, "mm/dd/yy") & "'," & Replace(nValor, ",", ".") & ")"


cnConexaoUniversal.Execute cStringSQL

Atendimento_RegistraOcorrenciaInicialCheque = True

Exit Function
sdaksdjaks:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_RegistraOcorrenciaInicialCheque", vbInformation

End Function
Function Atendimento_RegistraContasAReceber(cTitulo As String, cDigito As String, cCodCliente As String, CNOME As String, _
                                            cCodForma As String, cForma As String, nValor As Currency, nValorRestante As Currency, _
                                            dEmissao As Date, dVencimento As Date, dDataResto As Date, nTipo As Integer, _
                                            nIncidencia As Integer, nJuros As Currency, cSituacao As String, nLoja As Integer, _
                                            Optional nIdRecBaixaMultipla As Double, Optional cnConexao As ADODB.Connection) As Boolean
On Error GoTo dkjakdja



Dim cStringSQL As String

cStringSQL = "insert into areceber (codigo,titulo,digito,codcliente,nome,codforma,forma,valor,valorrestante,emissao,vencimento," & _
                                   "dataresto,tipojuros,incidencia,juros,situacao,loja,CodigoOrc_BaixaMultipla) values (" & GerarNovoCodigoTabela(cnConexaoUniversal.ConnectionString, "areceber") & ",'" & cTitulo & "'," & _
                                   "'" & cDigito & "','" & cCodCliente & "','" & CNOME & "','" & cCodForma & "','" & cForma & "'," & _
                                   Replace(nValor, ",", ".") & "," & Replace(nValorRestante, ",", ".") & ",'" & Format(dEmissao, "mm/dd/yy") & "','" & Format(dVencimento, "mm/dd/yy") & "', " & _
                                   "'" & Format(dDataResto, "mm/dd/yy") & "'," & nTipo & "," & nIncidencia & "," & Replace(CStr(nJuros), ",", ".") & ",'" & cSituacao & "'," & nLoja & "," & nIdRecBaixaMultipla & ")"

'If cnConexao Is Nothing Then
   cnConexaoUniversal.Execute cStringSQL
'Else
'   cnConexao.Execute cStringSQL
'End If

Atendimento_RegistraContasAReceber = True

Exit Function
dkjakdja:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_RegistraContasAReceber", vbInformation

End Function

Public Function Efetiva_Crediario(vIncidencia As Double, vJuros As Double, vTipo As String, cControleCX As String, Optional frmOwner As Form, Optional bOS As Boolean, Optional nIdRecebimento As Double, Optional bUnificacao As Boolean) As Boolean
On Error GoTo Erro

If frmOwner Is Nothing Then Set frmOwner = Orcamento

With frmOwner
    .data7.Recordset.MoveFirst
    While Not .data7.Recordset.EOF
        If .data7.Recordset!controle = .data5.Recordset!controle Then
        
          If Not bUnificacao Then
             cDoc = Trim(CStr(.datPrimaryRs.Recordset!Codigo)) & IIf(bOS, "-" & Trim(CStr(nIdRecebimento)), "")
          Else
             cDoc = frmOwner.docgerado & "U"
          End If
          
          
          If Not Atendimento_RegistraContasAReceber(CStr(cDoc), .data7.Recordset!parcela, .txtFields(2), .dbcombo1, _
                                                 .data5.Recordset!CodForma, .data5.Recordset!Forma, .data7.Recordset!valor, _
                                                 .data7.Recordset!valor, date, .data7.Recordset!Data, .data7.Recordset!Data, _
                                                 CInt(vTipo), CInt(vIncidencia), CCur(vJuros), "N", Form1.lojaAtual.Recordset!Codigo) Then
                                                 
                                                 Exit Function 'Sai com Erro
          End If
      
         End If
         .data7.Recordset.MoveNext
     Wend
End With

Efetiva_Crediario = True

Exit Function
Erro:
MsgBox "Erro ao efetivar as parcelas do cridiário." & Err.Description, vbCritical, "Automação DinnamuS"
Efetiva_Crediario = False
 
 
End Function




Public Sub Alterar_Parcorc(ByVal cOrcamento, ByVal nParcela, ByVal dData, ByVal nValor, ByVal cControle, ByVal cTipo, ByVal cTipoDoc, ByVal cDestino, ByVal nCartao, ByVal cAvista, Optional frmOwner As Form)
On Error GoTo kdjskjsd


        If frmOwner Is Nothing Then Set frmOwner = Orcamento
         

        With frmOwner.data7.Recordset
             !Codigo = cOrcamento
             !parcela = nParcela
             !Data = dData
             !valor = nValor
             !controle = cControle
             !TIPO = cTipo
             !tipodoc = cTipoDoc
             !destino = cDestino
             !Cartao = nCartao
             !avista = cAvista
             .Update
        End With
Exit Sub
kdjskjsd:
MsgBox Err.Description
Resume Next
End Sub
Public Sub Incluir_Parcorc_Servico(ByVal cOrcamento, ByVal nParcela, ByVal dData, ByVal nValor, ByVal cControle, ByVal cTipo, ByVal cTipoDoc, ByVal cDestino, ByVal nCartao, ByVal cAvista, Optional frmOwner As Form)
On Error GoTo kdjskjsd

        If frmOwner Is Nothing Then Set frmOwner = Orcamento
        
        With frmOwner.data7.Recordset
             .AddNew
             '!idunico = GerarNovoCodigoTabela(frmOwner.data7.ConnectionString, "parcorc")
             !Codigo = cOrcamento
             !parcela = nParcela
             !Data = dData
             !valor = nValor
             !controle = cControle
             !TIPO = cTipo
             !tipodoc = cTipoDoc
             !destino = cDestino
             !Cartao = nCartao
             !avista = cAvista
             .Update
        End With
        
Exit Sub
kdjskjsd:
MsgBox Err.Description
Resume Next
End Sub

Public Sub Incluir_Parcorc(ByVal cOrcamento, ByVal nParcela, ByVal dData, ByVal nValor, ByVal cControle, ByVal cTipo, ByVal cTipoDoc, ByVal cDestino, ByVal nCartao, ByVal cAvista, Optional frmOwner As Form)
On Error GoTo kdjskjsd

        If frmOwner Is Nothing Then Set frmOwner = Orcamento
        
        With frmOwner.data7.Recordset
             .AddNew
             !Idunico = GerarNovoCodigoTabela(frmOwner.data7.ConnectionString, "parcorc")
             !Codigo = cOrcamento
             !parcela = nParcela
             !Data = dData
             !valor = nValor
             !controle = cControle
             !TIPO = cTipo
             !tipodoc = cTipoDoc
             !destino = cDestino
             !Cartao = nCartao
             !avista = cAvista
             .Update
        End With
        
Exit Sub
kdjskjsd:
MsgBox Err.Description
Resume Next
End Sub
Public Sub Incluir_cheque(ByVal cOrc, ByVal nParcela, ByVal dEmisao, ByVal dDepositar, ByVal nValor, ByVal cNomeCliente, ByVal cTitular, ByVal cCPFCliente, ByVal cCPFtitular, ByVal cCodCliente, ByVal cControle, Optional frmOwner As Form)
On Error GoTo skdjskj

          If frmOwner Is Nothing Then Set frmOwner = ChequesOrc

          With frmOwner.datPrimaryRs.Recordset
               .AddNew
               !orc = cOrc & IIf(IsEmpty(cControle), "", "-" & cControle)
               !parcela = nParcela
               !depositar = dEmisao
               !depositar = dDepositar
               !valor = nValor
               !NomeCliente = cNomeCliente
               !titular = cTitular
               !cpftitular = cCPFCliente
               !CPFCLIENTE = cCPFtitular
               !CodCliente = cCodCliente
               !controle = cControle
               .Update
           End With
Exit Sub
skdjskj:
MsgBox Err.Description
Resume Next
End Sub



Function Atendimento_RegistraCartaoDeCredito(ByRef nCodigoVenda As Double, cDoc As String, dEmissao As Date, cNomeCartao As String, _
                                             nCodigoCartao As String, nNumeroParcelas As Integer, nValorNominal As Currency, nAvista As Integer, _
                                             nIntervalo As Integer, nPercentual As Currency, cNomeCliente As String, nLoja As Integer, Optional nCodigoCliente As Double) As Boolean
On Error GoTo dkjdkfjk



Dim cStringSQL As String

nCodigoVenda = GerarNovoCodigoTabela(cnConexaoUniversal.ConnectionString, "vendascartao")

cStringSQL = "insert into VendasCartao (idunico,codigovenda,doc,emissao,nomecartao,codigocartao,numerodeparcelas, " & _
                                       "valornominal,avista, intervalo, percentual,nomecliente,loja,CodigoCliente) values (" & nCodigoVenda & "," & _
                                        nCodigoVenda & ",'" & cDoc & "','" & Format(dEmissao, "mm/dd/yy") & "','" & cNomeCartao & "'," & nCodigoCartao & "," & _
                                        nNumeroParcelas & "," & nValorNominal & "," & nAvista & "," & nIntervalo & "," & _
                                        Replace(nPercentual, ",", ".") & ",'" & cNomeCliente & "'," & nLoja & "," & nCodigoCliente & ")"
                                       
cnConexaoUniversal.Execute cStringSQL


Atendimento_RegistraCartaoDeCredito = True


Exit Function
dkjdkfjk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_RegistraCartaoDeCredito", vbInformation
 
 
End Function
Function Atendimento_ParcelaCartaoDeCredito(nCodigoVenda As Double, nParcela As Integer, dVencimento As Date, nParcelaNominal As Currency, nValorCredito As Currency) As Boolean
On Error GoTo dsjkdsjk


Dim cStringSQL As String

        cStringSQL = "insert into ParcVendaCartao(CodigoId,codigovenda,parcela,vencimento,valor,credito) values (" & GerarNovoCodigoTabela(cnConexaoUniversal.ConnectionString, "ParcVendaCartao") & "," & _
                     nCodigoVenda & "," & nParcela & ",'" & Format(dVencimento, "mm/dd/yy") & "'," & _
                     Replace(nParcelaNominal, ",", ".") & "," & Replace(nValorCredito, ",", ".") & ")"


cnConexaoUniversal.Execute cStringSQL

Atendimento_ParcelaCartaoDeCredito = True
         
Exit Function

dsjkdsjk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_RegistraParcelaCartaoDeCredito", vbInformation
 

End Function
Public Function Efetiva_Cartao(cControleCX As String, Optional frmOwner As Form, Optional bOS As Boolean, Optional nIdRecebimento As Double, Optional bUnificacao As Boolean) As Boolean
On Error GoTo Erro
Dim tmp_recordset As ADODB.Recordset
Dim nCodigoVenda As Double
Dim nTotalParcelas As Integer
Dim nPerc As Currency
Dim interv As Integer
Dim nParcela As Integer
Dim dDiaVencimento As Date
Dim nParcelaNominal As Currency

If frmOwner Is Nothing Then Set frmOwner = Orcamento

With frmOwner
        'If Not Atendimento_RegistraOcorrenciaCaixa("Orçamento Nº " & .datPrimaryRs.Recordset!Codigo, "Entrada", .data5.Recordset!FORMA, _
        '                "P", Date, Form1.lojaAtual.Recordset!Codigo, .data5.Recordset!valor, Trim(CStr(.datPrimaryRs.Recordset!Codigo)) & IIf(bOS, "-" & Trim(CStr(nIdRecebimento)), ""), _
        '                Form1.CodOperadorCaixa, Form1.CODCAIXA, .vCodigoControleCX) Then
'
'            Exit Function 'Sai com Erro
 '        End If
        .Cartoes.Refresh
    
        Set tmp_recordset = cnConexaoUniversal.Execute("select max(codigovenda) as expr1 from vendascartao with (nolock)")
    
        tmp_recordset.MoveFirst
        If IsNull(tmp_recordset!EXPR1) Then
            nCodigoVenda = 1
        Else
            nCodigoVenda = tmp_recordset!EXPR1 + 1
        End If
         
         
        If .Cartoes.Recordset.RecordCount > 0 Then
            .Cartoes.Recordset.MoveFirst
            If IsNull(.data5.Recordset!Cartao) = False Or .data5.Recordset!Cartao > 0 Then
                .Cartoes.Recordset.Find ("codigocartao=" & .data5.Recordset!Cartao)
            Else
                MsgBox "Erro no cadastro na forma de pagamento < " & UCase(.data5.Recordset!GRUPOFORMA) & " >." & vbCrLf & _
                "Não foi definida a operadora de cartão de crédito.", vbInformation, "DinnamuS"
                Exit Function
            End If
            If .Cartoes.Recordset.EOF Then
                Exit Function
            Else
                If .data5.Recordset!avista = "S" Then
                   nPerc = .Cartoes.Recordset!PercAvista
                Else
                   nPerc = .Cartoes.Recordset!PercAprazo
                End If
                perc = nPerc
                interv = .Cartoes.Recordset!intervalo
                nTotalParcelas = 0
                If .data7.Recordset.RecordCount > 0 Then
                   .data7.Recordset.MoveFirst
                   While Not .data7.Recordset.EOF
                         If .data7.Recordset!destino = "Cartao de Credito" And .data7.Recordset!controle = .data5.Recordset!controle Then
                            nTotalParcelas = nTotalParcelas + 1
                         End If
                         .data7.Recordset.MoveNext
                   Wend
                End If
                
                
                If Not Atendimento_RegistraCartaoDeCredito(nCodigoVenda, .txtFields(0) & IIf(bUnificacao, "U", ""), date, .Cartoes.Recordset!nome, _
                                                    .data5.Recordset!Cartao, Replace(CStr(nTotalParcelas), ",", "."), Replace(CStr(.data5.Recordset!valor), ",", "."), _
                                                    IIf(.data5.Recordset!avista = "S", 1, 0), interv, nPerc, _
                                                    .dbcombo1, _
                                                    Form1.lojaAtual.Recordset!Codigo, .txtFields(2)) Then
                    Exit Function
                End If
                 
                If .data5.Recordset!avista = "S" Then
                   nPerc = .Cartoes.Recordset!PercAvista
                Else
                   nPerc = .Cartoes.Recordset!PercAprazo
                End If
                perc = nPerc
                interv = .Cartoes.Recordset!intervalo
                nTotPar = nTotalParcelas
                nParcela = 1
                nParcelaNominal = CCur(.data5.Recordset!valor) / nTotPar
                dDataBase = date
                nDiasInt = .Cartoes.Recordset!intervalo
                
                .data7.Recordset.MoveFirst
                 
                While Not .data7.Recordset.EOF
                    If .data7.Recordset!controle = .data5.Recordset!controle Then
                        dDiaVencimento = DateAdd("d", nDiasInt, dDataBase)
                        DiaUtil = "N"
                        ESabado = "N"
                        EDomingo = "N"
                        EFeriado = "N"
                        While DiaUtil = "N"
                            .feriados.RecordSource = "select * from feriado where diaferiado=" & Format(dDiaVencimento, "mm/dd/yy")
                            .feriados.Refresh
                            If .feriados.Recordset.RecordCount > 0 Then
                                .feriados.Recordset.MoveFirst
                            End If
                            If .feriados.Recordset.RecordCount > 0 Then
                                EFeriado = "S"
                                dDiaVencimento = DateAdd("d", 1, dDiaVencimento)
                            Else
                                EFeriado = "N"
                            End If
                            If Weekday(dDiaVencimento) = 7 Then
                                dDiaVencimento = DateAdd("d", 2, dDiaVencimento)
                                ESabado = "S"
                            Else
                                ESabado = "N"
                            End If
                            If Weekday(dDiaVencimento) = 1 Then
                                dDiaVencimento = DateAdd("d", 1, dDiaVencimento)
                                EDomingo = "S"
                            Else
                                EDomingo = "N"
                            End If
                            If EFeriado = "N" And ESabado = "N" And EDomingo = "N" Then
                                DiaUtil = "S"
                            End If
                            ESabado = "N"
                            EDomingo = "N"
                            EFeriado = "N"
                        Wend
                        If Not Atendimento_ParcelaCartaoDeCredito(nCodigoVenda, nParcela, dDiaVencimento, nParcelaNominal, _
                                                            Round2(nParcelaNominal - nParcelaNominal * Val(nPerc) / 100, 2)) Then
                           Exit Function
                        End If
                         
                        nDiasInt = nDiasInt + .Cartoes.Recordset!intervalo
                        nParcela = nParcela + 1
                    End If
                    .data7.Recordset.MoveNext
                Wend
            End If
        End If

End With

Efetiva_Cartao = True

Exit Function
Erro:
 
MsgBox "Não foi possivel efetivar as parcelas do cartão." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & "Detalhes: " & Err.Description, ""), vbCritical, "Automação DinnamuS"
Efetiva_Cartao = False
 
End Function


Public Function Efetiva_Cheque(cControleCX As String, Optional frmOwner As Form, Optional bOS As Boolean, Optional nIdRecebimento As Double, Optional bUnificacao As Boolean) As Boolean
On Error GoTo Erro
Dim nChaveCheque As Double

Dim cStringSQL As String
Dim tmp_recordset As ADODB.Recordset

If frmOwner Is Nothing Then Set frmOwner = Orcamento

With frmOwner
        'If Not Atendimento_RegistraOcorrenciaCaixa("Orçamento Nº " & .datPrimaryRs.Recordset!Codigo, "Entrada", .data5.Recordset!FORMA, _
        '                "P", Date, Form1.lojaAtual.Recordset!Codigo, .data5.Recordset!valor, Trim(CStr(.datPrimaryRs.Recordset!Codigo)) & IIf(bOS, "-" & Trim(CStr(nIdRecebimento)), ""), _
        '                Form1.CodOperadorCaixa, Form1.CODCAIXA, .vCodigoControleCX) Then
        '
        '    Exit Function 'Sai com Erro
        ' End If
     
    cStringSQL = IIf(bOS, "orc='" & .txtFields(0) & "-" & .data5.Recordset!controle & "'", "orc='" & .txtFields(0) & IIf(bUnificacao, "U", "") & "-" & .data5.Recordset!controle & "'")
    ChequesOrc.datPrimaryRs.RecordSource = "select * from chequesorcamento where " & cStringSQL
    ChequesOrc.datPrimaryRs.Refresh
    .data7.Recordset.MoveFirst
    While Not .data7.Recordset.EOF
          If .data7.Recordset!controle = .data5.Recordset!controle Then
        
              If Not Atendimento_RegistraCheque(Trim(CStr(.datPrimaryRs.Recordset!Codigo)) & IIf(bOS, "-" & Trim(CStr(nIdRecebimento)), ""), CStr(ChequesOrc.datPrimaryRs.Recordset!chaveid), _
                                                IIf(IsNull(ChequesOrc.datPrimaryRs.Recordset!parcela), "", ChequesOrc.datPrimaryRs.Recordset!parcela), _
                                                .data7.Recordset!Data, date, .data7.Recordset!valor, _
                                                IIf(IsNull(ChequesOrc.datPrimaryRs.Recordset!Banco), "", ChequesOrc.datPrimaryRs.Recordset!Banco), _
                                                IIf(IsNull(ChequesOrc.datPrimaryRs.Recordset!conta), "", ChequesOrc.datPrimaryRs.Recordset!conta), _
                                                IIf(IsNull(ChequesOrc.datPrimaryRs.Recordset!agencia1), "", ChequesOrc.datPrimaryRs.Recordset!agencia1), _
                                                IIf(IsNull(ChequesOrc.datPrimaryRs.Recordset!numerocheque), "", ChequesOrc.datPrimaryRs.Recordset!numerocheque), _
                                                "0", "A DEPOSITAR", _
                                                .data7.Recordset!Data, Form1.lojaAtual.Recordset!Codigo, .txtFields(2), _
                                                IIf(IsNull(ChequesOrc.datPrimaryRs.Recordset!CPFCLIENTE), "", ChequesOrc.datPrimaryRs.Recordset!CPFCLIENTE), _
                                                .dbcombo1, IIf(IsNull(ChequesOrc.datPrimaryRs.Recordset!titular), "", ChequesOrc.datPrimaryRs.Recordset!titular), _
                                               IIf(IsNull(ChequesOrc.datPrimaryRs.Recordset!cpftitular), "", ChequesOrc.datPrimaryRs.Recordset!cpftitular), 0, _
                                               IIf(IsNull(ChequesOrc.datPrimaryRs.Recordset!codtitular), "0", ChequesOrc.datPrimaryRs.Recordset!codtitular)) Then
                                                              
                 Exit Function
            End If
            
            Set tmp_recordset = cnConexaoUniversal.Execute("select chaveid from cheques where numero='" & Trim(CStr(.datPrimaryRs.Recordset!Codigo)) & IIf(bOS, "-" & Trim(CStr(nIdRecebimento)), "") & "' and orc='" & CStr(ChequesOrc.datPrimaryRs.Recordset!chaveid) & "'")
            If tmp_recordset.RecordCount > 0 Then
               nChaveCheque = tmp_recordset!chaveid
            Else
               Exit Function
            End If
            If Not Atendimento_RegistraOcorrenciaInicialCheque(CDbl(nChaveCheque), "0", "A Depositar", .data7.Recordset!Data, IIf(IsNull(ChequesOrc.datPrimaryRs.Recordset!valor), 0, ChequesOrc.datPrimaryRs.Recordset!valor)) Then
               Exit Function
            End If
            ChequesOrc.datPrimaryRs.Recordset.MoveNext
        End If
        .data7.Recordset.MoveNext
    Wend
End With

Efetiva_Cheque = True

Exit Function
Erro:
MsgBox "Não foi possível efetivar as parcelas do(s) cheque(s)." & vbCrLf & vbCrLf & Err.Description, vbCritical, "Automação DinnamuS"
 
 
End Function

Public Function Efetiva_Dinheiro(cControleCX As String, Optional frmOwner As Form, Optional bObs As Boolean, Optional nIdRecebimento As Double, Optional bCondicional As Boolean) As Boolean
On Error GoTo Erro
Dim dDataRecebimento As Date
Dim nValor As Currency

If frmOwner Is Nothing Then Set frmOwner = Orcamento
  
With frmOwner
    .data5.Recordset.MoveFirst
    While Not .data5.Recordset.EOF
          nValor = .data5.Recordset!valor
          dDataRecebimento = .data5.Recordset!datafat
          If Not Atendimento_RegistraOcorrenciaCaixa("Orçamento Nº " & .datPrimaryRs.Recordset!Codigo, "Entrada", .data5.Recordset!Forma, _
                    "P", dDataRecebimento, Form1.lojaAtual.Recordset!Codigo, CCur(nValor), Trim(CStr(.datPrimaryRs.Recordset!Codigo)) & IIf(bObs, "-" & Trim(CStr(nIdRecebimento)), ""), _
                     CInt(CodOperadorCaixa), CInt(cCodCaixa), cControleCX) Then
             Exit Function 'Sai com Erro
          End If
        .data5.Recordset.MoveNext
    Wend
End With

Efetiva_Dinheiro = True

Exit Function
Erro:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Efetiva_Dinheiro", vbInformation
Efetiva_Dinheiro = False
 
End Function

Public Function VerificaVenda() As Boolean
On Error GoTo Erro
Dim nValorCaixa As Currency
Dim nValorFormas As Currency
Dim tmp_recordset As New ADODB.Recordset
Dim cStringSQLValidacao As String
With Orcamento
    
    'Soma Caixa
    
    cStringSQLValidacao = "SELECT PAGTOORC.FORMA  , SUM(PAGTOORC.VALOR) VALOR_FORMA  FROM PAGTOORC " & _
                         "Where Pagtoorc.Codigo = " & .datPrimaryRs.Recordset!Codigo & _
                         "GROUP BY PAGTOORC.FORMA"


     Set tmp_recordset = cnConexaoUniversal.Execute(cStringSQLValidacao)
     
     With tmp_recordset
          If .RecordCount = 0 Then Exit Function
          
          .MoveFirst
          While Not .EOF
                     
                    
                    nValorFormas = IIf(IsNull(!VALOR_FORMA), 0, !VALOR_FORMA)
                    
                    nValorCaixa = cnConexaoUniversal.Execute("select case when sum(valor) is null then 0 else sum(valor) end Valor_Caixa from caixa where codigoorc='" & Orcamento.datPrimaryRs.Recordset!Codigo & "' and conta='" & !Forma & "'")!Valor_Caixa
                    
                    If nValorCaixa <> nValorFormas Then Exit Function
                    
                    .MoveNext
          Wend
     End With
     
    
     VerificaVenda = True
    
End With

Exit Function
Erro:
MsgBox Err.Description
VerificaVenda = False
 
End Function


Function Atendimento_AtualizaLiquido_Custo_Itensorc(nIdItensorc As Double, nLiquido As Currency, nCusto As Currency, nCodigoVenda As Double, Optional nCodigoOp As Integer, Optional nCodigoVendedor As Double, Optional nLoja As Integer, Optional bVendaCondicional As Boolean, Optional nIdItensGrade As Double, Optional cNomeModulo As String, Optional dDataComissao As Date, Optional cConexao As ADODB.Connection) As Boolean

On Error GoTo kskdjsk

Dim nPercentualComissao As Currency
Dim cStringSQL As String
Dim cNomeTabelaPagamento As String
Dim cNomeTabelaItens As String

If nCodigoOp = 0 Then
   cNomeTabelaPagamento = "pagtoorc"
Else
   cNomeTabelaPagamento = "pagtoservico"
End If

Dim rst_SomatariaFormas As ADODB.Recordset
cStringSQL = "select case when forma = '1.1' then 'AV' ELSE 'AP' END TIPO ,SUM(valor) VALOR from " & cNomeTabelaPagamento & " where codigo=" & nCodigoVenda & _
            " GROUP BY case when forma = '1.1' then 'AV' ELSE 'AP' END"

Set rst_SomatariaFormas = cnConexaoUniversal.Execute(cStringSQL)

With rst_SomatariaFormas
     If .RecordCount > 0 Then
        Dim nValorAV As Currency
        Dim nValorAP As Currency
        Dim nTotalFormas As Currency
        Dim nPercAV As Currency
        Dim nPercAP As Currency
        Dim nCustoAP As Currency
        Dim nCustoAV As Currency
        Dim nLucroAP As Currency
        Dim nLucroAV As Currency
        
        .MoveFirst
        While Not .EOF
                  If !TIPO = "AP" Then
                     nValorAP = !valor
                  ElseIf !TIPO = "AV" Then
                          nValorAV = !valor
                  End If
                  nTotalFormas = nTotalFormas + !valor
                  .MoveNext
        Wend
        If nTotalFormas = 0 Then nTotalFormas = 1
        
        nPercAP = Round2((nValorAP / nTotalFormas) * 100, 2)
        
        nPercAV = Round2((nValorAV / nTotalFormas) * 100, 2)
        
        nCustoAP = nCusto * Round2(nPercAP / 100, 2)
        
        nCustoAV = nCusto * Round2(nPercAV / 100, 2)
        
        nLucroAP = nLiquido * Round2(nPercAP / 100, 2) - nCustoAP
        
        nLucroAV = nLiquido * Round2(nPercAV / 100, 2) - nCustoAV
        
        
     End If
End With


If nCodigoOp = 0 Then
    cNomeTabelaItens = "itensorc"
ElseIf nCodigoOp = 1 Then
       cNomeTabelaItens = "itensacrescentados"
ElseIf nCodigoOp = 2 Then
       cNomeTabelaItens = "servicosrealizados"
End If
nPercentualComissao = Atendimento_ObterComissao_Atendente(nCodigoVendedor, nLoja, nIdItensGrade, cNomeModulo, IIf(nCodigoOp = 2, 1, 0))

If nPercentualComissao < 0 Then Exit Function
Debug.Print nLiquido
Debug.Print nCusto
cStringSQL = "update " & cNomeTabelaItens & " set liquido=" & Replace(nLiquido, ",", ".") & ",custo=" & Replace(nCusto, ",", ".") & ",custo_av=" & Replace(nCustoAV, ",", ".") & ",custo_ap=" & Replace(nCustoAP, ",", ".") & ",lucro_ap=" & Replace(nLucroAP, ",", ".") & ",lucro_av=" & Replace(nLucroAV, ",", ".") & _
IIf(Not bVendaCondicional, ", DataComissao='" & Format(dDataComissao, "mm/dd/yy") & "', ComissaoVendedor=" & Replace(CStr(Round2((nLiquido * (nPercentualComissao / 100)), 2)), ",", "."), "") & _
" where idunico=" & nIdItensorc

cnConexaoUniversal.Execute cStringSQL

Atendimento_AtualizaLiquido_Custo_Itensorc = True

Exit Function
kskdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_AtualizaLiquido_Custo_Itensorc", vbInformation
 
End Function
Function Atendimento_PrecoDeCusto(nIG_ChaveUnica As Double, Optional cConexao As ADODB.Connection) As Currency
On Error GoTo sdjdkjk


 Atendimento_PrecoDeCusto = cnConexaoUniversal.Execute("select isnull(ultimopreco,0) PrecoCusto from cadproduto cp inner join itensgradeproduto ig on ig.codigo=cp.chaveunica where ig.chaveunica=" & nIG_ChaveUnica)!PrecoCusto




Exit Function
sdjdkjk:
MsgBox Err.Description

End Function
Function Atendimento_ObterComissao_Atendente(nCodigoVendedor As Double, nLoja As Integer, nIdGradeProduto As Double, cNomeModulo As String, nTipoItem As Integer) As Currency
On Error GoTo skdsjdjsk
Dim nComissaoVendedor As Currency
Dim nComissaoDiferenciadaProduto As Currency
Dim cStringSQL As String

'nTipoItem  =0 Produto
'nTipoItem  =1 Servico

Atendimento_ObterComissao_Atendente = -1

If nTipoItem = 0 Then
   nComissaoDiferenciadaProduto = cnConexaoUniversal.Execute("select case when cp.comissaoadicional is null or cp.comissaoadicional=0 then 0 else cp.ComissaoAdicional end ComissaoAdicional from cadproduto cp inner join Itensgradeproduto Ig on cp.Chaveunica=ig.Codigo where ig.Chaveunica=" & nIdGradeProduto)!ComissaoAdicional
   If nComissaoDiferenciadaProduto > 0 Then
      Atendimento_ObterComissao_Atendente = nComissaoDiferenciadaProduto
      Exit Function
   End If
End If

If cnConexaoUniversal.Execute("select count(*) TotalPerfilVendedor from Vendedor_ComissaoPerfilModulo V_CPM Inner join Vendedor_ModuloVenda V_MV ON V_MV.CodModulo=V_CPM.CodModulo Inner Join Vendedor V on V.Chaveunica=V_CPM.CodVendedor where V.Codigo=" & nCodigoVendedor & " and V_MV.NomeModulo='" & cNomeModulo & "'")!TotalPerfilVendedor > 0 Then
  If nTipoItem = 0 Then
     nComissaoVendedor = Atendimento_ObterComissao_Atendente_RetornaPercentualPerfilComissao_Produto(nIdGradeProduto, nCodigoVendedor, cNomeModulo)
     
  Else
     nComissaoVendedor = Atendimento_ObterComissao_Atendente_RetornaPercentualPerfilComissao_Servico(nIdGradeProduto, nCodigoVendedor, cNomeModulo)
  End If
Else
   nComissaoVendedor = Atendimento_ObterComissao_Vendedor(nCodigoVendedor, nLoja)
End If

If nComissaoVendedor < 0 Then Exit Function


Atendimento_ObterComissao_Atendente = nComissaoVendedor

Exit Function
skdsjdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_Excluir_Pagto_Servico", vbInformation
 
 
End Function



Function Atendimento_ObterComissao_Atendente_RetornaPercentualPerfilComissao_Produto(nIdGradeProduto As Double, nCodigoVendedor As Double, cNomeModulo As String)
On Error GoTo skdsjdjsk

Dim cStringSQL  As String
Dim rstTmp As New ADODB.Recordset
cStringSQL = "select Case when V_GP.Percentual is null then 0 else V_GP.Percentual end PercentualComissao from Vendedor_Grupo_Produto V_GP " & _
                "inner join Vendedor_ComissaoPerfilModulo V_CPM  " & _
                "on V_CPM.CodPerfilComissaoModulo=V_GP.CodPerfilComissaoModulo " & _
                "inner join Vendedor_ModuloVenda V_MV " & _
                "on V_MV.CodModulo=V_CPM.CodModulo " & _
                "Inner Join Vendedor V " & _
                "on V.Chaveunica=V_CPM.CodVendedor " & _
                "inner join Cadproduto CP " & _
                "on CP.Grupo=V_GP.CodigoGrupo " & _
                "Inner join Itensgradeproduto IG " & _
                "on Ig.Codigo=Cp.chaveunica " & _
                "Where IG.Chaveunica=" & nIdGradeProduto & " and V.Codigo=" & nCodigoVendedor & " and V_MV.NomeModulo='" & cNomeModulo & "' "
Set rstTmp = cnConexaoUniversal.Execute(cStringSQL)
If rstTmp.RecordCount > 0 Then
   Atendimento_ObterComissao_Atendente_RetornaPercentualPerfilComissao_Produto = rstTmp!PercentualComissao
Else
   Atendimento_ObterComissao_Atendente_RetornaPercentualPerfilComissao_Produto = 0
End If


Exit Function
skdsjdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_ObterComissao_Atendente_RetornaPercentualPerfilComissao_Produto", vbInformation
Atendimento_ObterComissao_Atendente_RetornaPercentualPerfilComissao_Produto = -1
End Function
Function Atendimento_ObterComissao_Atendente_RetornaPercentualPerfilComissao_Servico(nIdServico As Double, nCodigoVendedor As Double, cNomeModulo As String)
On Error GoTo skdsjdjsk

Dim cStringSQL  As String

cStringSQL = "select Case when V_GS.Percentual is  null then 0 else V_GS.Percentual end PercentualComissao from Vendedor_Grupo_Servico V_GS " & _
                "inner join Vendedor_ComissaoPerfilModulo V_CPM  " & _
                "on V_CPM.CodPerfilComissaoModulo=V_GS.CodPerfilComissaoModulo " & _
                "inner join Vendedor_ModuloVenda V_MV " & _
                "on V_MV.CodModulo=V_CPM.CodModulo " & _
                "Inner Join Vendedor V " & _
                "on V.Chaveunica=V_CPM.CodVendedor " & _
                "inner join TabelaDeServicos TS " & _
                "on TS.CodGrupo=V_GS.CodigoGrupo " & _
                "Where TS.Codigo=" & nIdServico & " and V.Codigo=" & nCodigoVendedor & " and V_MV.NomeModulo='" & cNomeModulo & "' "

Atendimento_ObterComissao_Atendente_RetornaPercentualPerfilComissao_Servico = cnConexaoUniversal.Execute(cStringSQL)!PercentualComissao

Exit Function
skdsjdjsk:
    MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_ObterComissao_Atendente_RetornaPercentualPerfilComissao_Servico", vbInformation
    Atendimento_ObterComissao_Atendente_RetornaPercentualPerfilComissao_Servico = -1
End Function

Function Atendimento_ObterComissao_Vendedor(nCodigoVendedor As Double, nLoja As Integer) As Currency
Dim nComissaoVendedor As Currency
Dim cStringSQL As String

cStringSQL = "select case when comissao is null then 0 else comissao end Comissao from vendedor where codigo=" & nCodigoVendedor & " and loja=" & nLoja
Dim rstTmp As New ADODB.Recordset

Set rstTmp = cnConexaoUniversal.Execute(cStringSQL)
If rstTmp.RecordCount > 0 Then
    rstTmp.MoveFirst
    nComissaoVendedor = rstTmp!comissao
End If
Atendimento_ObterComissao_Vendedor = nComissaoVendedor

Exit Function
skdsjdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_ObterComissao_Vendedor", vbInformation
End Function
Function Atendimento_Excluir_Pagto_Servico(nCodigoRecebimento As Double, nIdRegistro As Double, cControleParcelas As String) As Boolean
On Error GoTo skdsjdjsk

Dim cStringSQL As String

cStringSQL = "delete from pagtoServico where idunico=" & nIdRegistro & " ; delete from parcServico where codigo=" & nCodigoRecebimento & " and controle='" & cControleParcelas & "'"

cnConexaoUniversal.Execute cStringSQL

Atendimento_Excluir_Pagto_Servico = True

Exit Function
skdsjdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_Excluir_Pagto_Servico", vbInformation

End Function
Function Atendimento_Excluir_ChequeOrc_Os(cCodigoRecebimento As String) As Boolean
On Error GoTo fkjdkfjdk

Dim cStringSQL As String

cStringSQL = "delete from chequesorcamento where orc='" & cCodigoRecebimento & "'"

cnConexaoUniversal.Execute cStringSQL

Atendimento_Excluir_ChequeOrc_Os = True

Exit Function
fkjdkfjdk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_Excluir_ChequeOrc_Os", vbInformation

End Function



Function VendaCondicional_AlteraQT_Item_ACAO(nIdItem As Double, ncodproduto As Double, nQTAntiga As Currency, nQtNova As Currency, nLoja As Integer, nFilial As Integer) As Boolean
On Error GoTo skjdskkj

If nQTAntiga < nQtNova Then
   nQtBaixar = nQtNova - nQTAntiga
   If Atendimento_EstoqueAtual_SQL(ncodproduto, nFilial) < nQtBaixar Then
      MsgBox "O Estoque atual do item não possue saldo suficiente para realizar esta operacão", vbInformation, "Venda Condicional"
      Exit Function
   End If
End If
If nQtNova = 0 Then nQtBaixar = nQTAntiga

If Not VendaCondicional_AlteraQT_VerificaMovimentacao() Then
   MsgBox "Os tipos de movimentação utilizados por esta movimentação " & vbCrLf & vbCrLf & "NÃO ESTÃO CORRETAMENTE CONFIGURADOS" & vbCrLf & vbCrLf & cMensagemContateOSuporte, vbInformation, "Venda Condicional"
   Exit Function
End If

If Not VendaCondicional_AlteraQT_ModificarItensorc_SQL(nIdItem, nQtNova) Then Exit Function

If Not VendaCondicional_AlteraQT_ModificarEstoqueAtual(nIdItem, ncodproduto, nQTAntiga, nQtNova, nLoja, nFilial) Then Exit Function

VendaCondicional_AlteraQT_Item_ACAO = True

Exit Function
skjdskkj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 4) & "VendaCondicional_AlteraQT_Item_ACAO", vbInformation

End Function
Function VendaCondicional_AlteraQT_ModificarItensorc_SQL(nIdItensorc As Double, nQtNova As Currency) As Boolean
On Error GoTo skjdskkj

Dim cStringSQL As String

If nQtNova = 0 Then
   cStringSQL = "delete from itensorc where idunico=" & nIdItensorc
Else
   cStringSQL = "update itensorc set quantidade =" & Replace(CStr(nQtNova), ",", ".") & ",total=" & Replace(CStr(nQtNova), ",", ".") & "*(case when PRECO is null then 0 else PRECO end)-(case when descv is null then 0 else descv end)  where idunico=" & nIdItensorc
End If
cnConexaoUniversal.Execute cStringSQL

VendaCondicional_AlteraQT_ModificarItensorc_SQL = True

Exit Function
skjdskkj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 4) & cStringSQL & vbCrLf & "VendaCondicional_AlteraQT_ModificarItensorc_SQL", vbInformation

End Function
Function Atendimento_EstoqueAtual_SQL(nIdProduto As Double, nFilial As Integer) As Currency
On Error GoTo dkskdslkl

Dim cStringSQL As String
Dim nEstoqueAtual As Currency

cStringSQL = "select  " & IIf(nFilial > 0, " (case when EF.Estoque is null then 0 else EF.Estoque end) ", " (case when IG.EstoqueInicial is null then 0 else IG.EstoqueInicial end ) ") & " Estoque from itensgradeproduto IG left outer join EstoqueFilial EF on EF.codigoproduto=IG.chaveunica and IG.Loja=EF.CodigoLoja where IG.chaveunica=" & nIdProduto & IIf(nFilial > 0, " and EF.CodigoFilial=" & nFilial, "")

nEstoqueAtual = cnConexaoUniversal.Execute(cStringSQL)!estoque

Atendimento_EstoqueAtual_SQL = nEstoqueAtual

Exit Function
dkskdslkl:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 4) & cStringSQL & vbCrLf & "Atendimento_EstoqueAtual_SQL", vbInformation
End Function
Function VendaCondicional_AlteraQT_ModificarEstoqueAtual(nIdItensorc As Double, nCodigoProduto As Double, nQTAntiga As Currency, nQtNova As Currency, nLoja As Integer, nFilial As Integer) As Boolean

On Error GoTo skjdskkj
Dim rstItem As New ADODB.Recordset
Dim cStringSQL As String
Dim nCodTipoMovEst As Integer
Dim cNomeTipoMovEst As String
Dim cTipoMovEst As String
Dim nCodigoMov As Double

If nQTAntiga < nQtNova Then
    nCodTipoMovEst = 4
    cNomeTipoMovEst = "Ajuste de Saida"
    cTipoMovEst = "S"
Else
    nCodTipoMovEst = 3
    cNomeTipoMovEst = "Ajuste de Entrada"
    cTipoMovEst = "E"
End If

nCodigoMov = Atendimento_CriaDetalheMovimentacao(nCodTipoMovEst, -nIdItensorc, 0, False, 0, nFilial)
 
If nCodigoMov = 0 Then Exit Function

If Not Atendimento_RegistraItensMovEstoque(nCodigoMov, nCodigoProduto, CStr(nCodTipoMovEst), cNomeTipoMovEst, cTipoMovEst, date, _
    Abs(nQTAntiga - nQtNova), nLoja) Then Exit Function
    
If Not Atendimento_BaixaEstoque(nCodigoProduto, IIf(nQtNova = 0, nQTAntiga, Abs(nQTAntiga - nQtNova)), cTipoMovEst) Then Exit Function

If nFilial > 0 Then If Not Atendimento_BaixaEstoque_Filial(nCodigoProduto, IIf(nQtNova = 0, nQTAntiga, Abs(nQTAntiga - nQtNova)), cTipoMovEst, nFilial, nLoja) Then Exit Function
 
VendaCondicional_AlteraQT_ModificarEstoqueAtual = True

Exit Function
skjdskkj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 4) & cStringSQL & vbCrLf & "VendaCondicional_AlteraQT_ModificarEstoqueAtual", vbInformation

End Function
Function VendaCondicional_AlteraQT_VerificaMovimentacao() As Boolean

On Error GoTo skjdskkj
Dim clTipoMov As New clTipoMovimentacaoEstoque
With clTipoMov
       .Codigo = 4
       .nome = "Ajusta de Saida"
       .TIPO = "S"
       If Atendimento_VerificarMovimentacao_SQL(clTipoMov).Codigo <> 4 Then Exit Function
     
       .Codigo = 3
       .nome = "Ajuste Entrada"
       .TIPO = "E"
       
       If Atendimento_VerificarMovimentacao_SQL(clTipoMov).Codigo <> 3 Then Exit Function
End With

VendaCondicional_AlteraQT_VerificaMovimentacao = True

Exit Function
skjdskkj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 4) & "VendaCondicional_AlteraQT_VerificaMovimentacao", vbInformation

End Function
Public Function ReservarCotacao(nCodigoCotacaoReservar As Double, bSituacao As Boolean, Optional nCodigoGerente As Integer, Optional bVenderSemEstoque As Boolean) As Collection
On Error GoTo dkjfdkj

Dim clRetorno As New Collection

If dDaoDinnamusGeral Is Nothing Then Set dDaoDinnamusGeral = New DAO_DinnamuS.conexao

With dDaoDinnamusGeral
     .AbrirConexaoUniversal True
     .IniciarTransaction
     Set clRetorno = ReservarCotacao_SQL(nCodigoCotacaoReservar, bSituacao, nCodigoGerente, bVenderSemEstoque)
     If clRetorno(1) Then
        .GravarTransacao
     Else
        .DefazerTransacao
     End If
     .FechaConexaoUniversal True, True
End With

Set ReservarCotacao = clRetorno

Exit Function
dkjfdkj:
MsgBox Err.Description

End Function
Private Function ReservarCotacao_SQL(nCodigoCotacaoReservado As Double, bSituacao As Boolean, nCodigoGerente As Integer, Optional bVenderSemEstoque As Boolean) As Collection
On Error GoTo dkjfdkj
Dim bRetorno As Boolean
Dim clRetorno As New Collection
Dim cStringVerificacao As String
If Not bSituacao Then
   If Not bVenderSemEstoque Then
     cStringVerificacao = ReservarCotacao_SQL_VerificarDisponibilidade(nCodigoCotacaoReservado)
     If cStringVerificacao = "-1" Then
        bRetorno = False
     End If
   End If
End If
If cStringVerificacao <> "-1" And Len(Trim(cStringVerificacao)) = 0 Then
   bRetorno = dDaoDinnamusGeral.ExecutaSQL("update dadosorc set recebido=" & IIf(Not bSituacao, "'N' , CodigoGerenteManteveReserva=" & nCodigoGerente, "null , CodigoGerenteManteveReserva=null") & " where codigo=" & nCodigoCotacaoReservado)
End If
clRetorno.Add bRetorno
clRetorno.Add cStringVerificacao

Set ReservarCotacao_SQL = clRetorno

Exit Function
dkjfdkj:
MsgBox Err.Description

End Function
Function ReservarCotacao_SQL_VerificarDisponibilidade(nCodigoCotacaoReservado) As String
On Error GoTo kjfdkj
Dim rstTmp As New ADODB.Recordset
Dim cStringRetorno As String

Dim cStringSQL As String

cStringSQL = " select  io.codprod,max(io.descricao) + ' '+ isnull(max(io.nomecor),'') + ' ' + isnull(max(io.codtam),'') descricao from itensorc io  " & _
             " inner join itensgradeproduto ig on io.codprod=ig.chaveunica " & _
             " Where isnull(io.estoqueok,0)<>1 and io.codigo = " & nCodigoCotacaoReservado & _
             " group by io.codigo,io.codprod " & _
             " having sum(io.quantidade) > " & _
             " (isnull(max(ig.estoqueinicial),0) -(select isnull(sum(ri.quantidade),0) from  vw_reserva_item ri where ri.codprod=io.codprod )) "
             
             
Set rstTmp = dDaoDinnamusGeral.GerarResultSet(cStringSQL)

With rstTmp
     If .RecordCount > 0 Then
        .MoveFirst
            While Not .EOF
                  cStringRetorno = cStringRetorno & !descricao & vbCrLf & vbCrLf
                  .MoveNext
                  
        Wend
     End If
End With

ReservarCotacao_SQL_VerificarDisponibilidade = cStringRetorno

Exit Function
kjfdkj:
MsgBox Err.Description
cStringRetorno = "-1"

End Function


Function ExisteVendaEfetivada(nCodigo As Double) As Boolean
On Error GoTo djskj

dDaoDinnamusGeral.AbrirConexaoUniversal True

If dDaoDinnamusGeral.GerarResultSet("select 1 from dadosorc where recebido='S' and codigo=" & nCodigo).RecordCount > 0 Then
   ExisteVendaEfetivada = True
End If


Exit Function
djskj:
MsgBox Err.Description

End Function
Function TransformaVendaEmCotacao(nCodigoVenda As Double) As Boolean
On Error GoTo kfdkfjk

cnConexaoUniversal.Execute "update dadosorc set coo =null,recebido='N',feito='N',controlecx=null,objetocaixa=null,codcaixa=null where codigo=" & nCodigoVenda
cnConexaoUniversal.Execute "update pagtoorc set controlecx=null,codcaixa=null,objetocaixa=null where codigo=" & nCodigoVenda
cnConexaoUniversal.Execute "update itensorc set estoqueok=null where codigo=" & nCodigoVenda

TransformaVendaEmCotacao = True

Exit Function
kfdkfjk:
MsgBox Err.Description
End Function





Function GravarLog_Impressao(dDaoCnx As DAO_DinnamuS.conexao, cModulo As String, nCodigoVenda As Double) As Boolean
On Error GoTo skjdskj

Dim cStringSQL As String
Dim cCampo As String

cCampo = IIf(cModulo = "Cotação", "ImpressoCotacao", "ImpressoVenda")

cStringSQL = "update dadosorc set " & cCampo & "=isnull(" & cCampo & ",0)+1 where Codigo=" & nCodigoVenda

GravarLog_Impressao = dDaoCnx.ExecutaSQL(cStringSQL)

Exit Function
skjdskj:
MsgBox Err.Description
End Function


Public Function VerificarHostGerencial() As Boolean
On Error GoTo dfkjdkfj

If IIf(IsNull(Form1.lojaAtual.Recordset!ValidarHostGerencial), False, Form1.lojaAtual.Recordset!ValidarHostGerencial) Then
   Dim cNomeMicro As String
   cNomeMicro = cGetComputerName
   If Base64Decode(GetRegValue(HKEY_LOCAL_MACHINE, "SOFTWARE\DINNAMUS\CONFIG", "HostGerencial")) = Left(cNomeMicro, Len(cNomeMicro) - 1) Then
      VerificarHostGerencial = True
   End If
Else
    VerificarHostGerencial = True
End If

Exit Function
dfkjdkfj:
MsgBox Err.Description

End Function


Public Function Atendimento_CancelarCotacao_MensagemErro() As String

Atendimento_CancelarCotacao_MensagemErro = Atendimento_CancelarCotacao_cMensagemErro

End Function
Public Function Atendimento_CancelarCotacao(nCodigoCotacao As Double, nTipoCancelamento As TipoCancelamento, nUsuario As Double, cMotivo As String, dData As Date, chora As String, nValor As Currency, nVendedor As Double, bGravarDadosNotaCancelada As Boolean, Optional bAbrirCnx As Boolean, Optional bUtilizarTransacao As Boolean, Optional bApagarDefinitivamenteCotacao As Boolean, Optional nSequencia As Double) As Boolean
On Error GoTo xskjskdjk

'0-Ext.Definitivo / 1-Ext.Reaprov. / 2 - Cancelamento de Cotacao Gravada / 3 - Cancelamento de Cotacao em Aberto

Dim bRetorno As Boolean

If bAbrirCnx Then
   If Not AbrirConexaoUniversal(True) Then Exit Function
End If


If Atendimento_CancelarCotacao_VerificarExistenciaCotacao(nCodigoCotacao) Then

    If bUtilizarTransacao Then
       cnConexaoUniversal.BeginTrans
    End If
    
    bRetorno = Atendimento_CancelarCotacao_Acao(nCodigoCotacao, nTipoCancelamento, nUsuario, cMotivo, dData, chora, bGravarDadosNotaCancelada, bApagarDefinitivamenteCotacao, nValor, nVendedor, nSequencia)
    
    If bUtilizarTransacao Then
        If bRetorno Then
           cnConexaoUniversal.CommitTrans
        Else
           cnConexaoUniversal.RollbackTrans
        End If
    End If
Else
    Atendimento_CancelarCotacao_cMensagemErro = "Documento não localizado"
End If

If bAbrirCnx Then
 TerminaConexao , True
End If

Atendimento_CancelarCotacao = bRetorno

Exit Function
xskjskdjk:
MsgBox Err.Description
End Function

Private Function Atendimento_CancelarCotacao_Acao(nCodigoCotacao As Double, nTipoCancelamento As TipoCancelamento, nUsuario As Double, cMotivo As String, dData As Date, chora As String, bGravarDadosNotaCancelada As Boolean, bApagarDefinitivamenteCotacao As Boolean, nValor As Currency, nVendedor As Double, nSequencia As Double) As Boolean
On Error GoTo xskjskdjk

'If Not Atendimento_GravarDadosNotaCancelada(nCodigoCotacao) Then Exit Function
Dim nCodigoCancelamento As Double

nCodigoCancelamento = Atendimento_CancelarCotacao_GravarDadosLogCancelamentoCotacao(nCodigoCotacao, nTipoCancelamento, nUsuario, cMotivo, dData, chora, nValor, nVendedor, nSequencia)

If nCodigoCancelamento = 0 Then Exit Function

If bGravarDadosNotaCancelada Then
    If Not Atendimento_CancelarCotaca_GravarDadosLogCancelamentoCotacao_TabelaVenda(nCodigoCancelamento, nCodigoCotacao) Then Exit Function
End If
If bApagarDefinitivamenteCotacao Then
   cnConexaoUniversal.Execute "delete from dadosorc where codigo=" & nCodigoCotacao
End If

Atendimento_CancelarCotacao_Acao = True

Exit Function
xskjskdjk:
MsgBox Err.Description
End Function
Private Function Atendimento_CancelarCotacao_GravarDadosLogCancelamentoCotacao(nCodigoCotacao As Double, nTipoCancelamento As TipoCancelamento, nUsuario As Double, cMotivo As String, dData As Date, chora As String, nValor As Currency, nVendedor As Double, nSequencia As Double) As Double
On Error GoTo zkdjskdj

Dim cStringSQL As String
Dim rstTmp As New ADODB.Recordset

rstTmp.Open "select top 0  * from Dados_Cancelamento", cnConexaoUniversal, adOpenStatic, adLockOptimistic

With rstTmp
     .AddNew
     !Data = dData
     !Hora = chora
     !Usuario = nUsuario
     !motivo = cMotivo
     !codigocotacao = nCodigoCotacao
     !TipoCancelamento = nTipoCancelamento
     !sequencia = nSequencia
     !valor = nValor
     !Vendedor = nVendedor
     .UpdateBatch adAffectAllChapters
     
     Atendimento_CancelarCotacao_GravarDadosLogCancelamentoCotacao = !CodigoCancelamento
End With

Exit Function
zkdjskdj:
MsgBox Err.Description

End Function

Private Function Atendimento_CancelarCotaca_GravarDadosLogCancelamentoCotacao_TabelaVenda(nCodigoCancelamento As Double, nCodigoCotacao As Double) As Boolean
On Error GoTo skfjskdjsk
Dim cListaCampos As String
Dim cStringSQL As String

cListaCampos = Atendimento_CancelarCotacao_GravarDadosLogCancelamentoCotacao_RetornaCamposBases("dadosorc")
cStringSQL = "insert into dadosorc_cancelado(CodigoCancelamento," & cListaCampos & ") select " & nCodigoCancelamento & "," & cListaCampos & " from Dadosorc where codigo=" & nCodigoCotacao
cnConexaoUniversal.Execute cStringSQL

cListaCampos = Atendimento_CancelarCotacao_GravarDadosLogCancelamentoCotacao_RetornaCamposBases("itensorc")
cStringSQL = "insert into itensorc_cancelado(CodigoCancelamento," & cListaCampos & ") select " & nCodigoCancelamento & "," & cListaCampos & " from itensorc where codigo=" & nCodigoCotacao
cnConexaoUniversal.Execute cStringSQL

cListaCampos = Atendimento_CancelarCotacao_GravarDadosLogCancelamentoCotacao_RetornaCamposBases("parcorc")
cStringSQL = "insert into parcorc_cancelado(CodigoCancelamento," & cListaCampos & ") select " & nCodigoCancelamento & "," & cListaCampos & " from parcorc where codigo=" & nCodigoCotacao
cnConexaoUniversal.Execute cStringSQL

cListaCampos = Atendimento_CancelarCotacao_GravarDadosLogCancelamentoCotacao_RetornaCamposBases("pagtoorc")
cStringSQL = "insert into pagtoorc_cancelado(CodigoCancelamento," & cListaCampos & ") select " & nCodigoCancelamento & "," & cListaCampos & " from pagtoorc where codigo=" & nCodigoCotacao
cnConexaoUniversal.Execute cStringSQL

cListaCampos = Atendimento_CancelarCotacao_GravarDadosLogCancelamentoCotacao_RetornaCamposBases("itensdevolvidos")
cStringSQL = "insert into itensdevolvidos_cancelado(CodigoCancelamento," & cListaCampos & ") select " & nCodigoCancelamento & "," & cListaCampos & " from itensdevolvidos where codigo=" & nCodigoCotacao
cnConexaoUniversal.Execute cStringSQL

Atendimento_CancelarCotaca_GravarDadosLogCancelamentoCotacao_TabelaVenda = True

Exit Function
skfjskdjsk:
MsgBox Err.Description
End Function

Private Function Atendimento_CancelarCotacao_GravarDadosLogCancelamentoCotacao_RetornaCamposBases(cNomeTabela As String) As String
On Error GoTo skdjskdj

Dim cStringRetorno As String
Dim rstCampos As ADODB.Recordset

Set rstCampos = cnConexaoUniversal.Execute("select Column_name from INFORMATION_SCHEMA.COLUMNS where table_name='" & cNomeTabela & "' and upper(column_name) <> 'ID'")
With rstCampos
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                   cStringRetorno = cStringRetorno & !Column_name & IIf(.AbsolutePosition < .RecordCount, ",", "")
                  .MoveNext
        Wend
     End If
End With

Atendimento_CancelarCotacao_GravarDadosLogCancelamentoCotacao_RetornaCamposBases = cStringRetorno

Exit Function
skdjskdj:
MsgBox Err.Description
End Function

Private Function Atendimento_CancelarCotacao_VerificarExistenciaCotacao(nCodigoCotacao As Double) As Boolean
On Error GoTo skdjskdj


If cnConexaoUniversal.Execute("Select 1 from dadosorc where codigo=" & nCodigoCotacao).RecordCount > 0 Then
   Atendimento_CancelarCotacao_VerificarExistenciaCotacao = True
End If

Exit Function
skdjskdj:
MsgBox Err.Description
End Function




'Function Atendimento_GravarDadosNotaCancelada(nCodigoCancelamento As double, nCodigoNota As double, Optional bABrirCNX As Boolean, Optional bUtilizarTransacao As Boolean) As Boolean
'On Error GoTo sdkjskdj
'Dim bRetornoAcao As Boolean'

'If bABrirCNX Then
'    If Not AbrirConexaoUniversal(True) Then Exit Function
'End If'

'If bUtilizarTransacao Then
'   cnConexaoUniversal.BeginTrans
'End If

'bRetornoAcao = Atendimento_GravarDadosNotaCancelada_Acao(nCodigoNota)

'If bUtilizarTransacao Then
   'If bRetornoAcao Then
      'cnConexaoUniversal.CommitTrans
   'Else
    '  cnConexaoUniversal.RollbackTrans
 '  End If
'End If

'If bABrirCNX Then
    'TerminaConexao , True
'End If


'Atendimento_GravarDadosNotaCancelada = True

'Exit Function
'sdkjskdj:
'MsgBox Err.Description

'End Function


Public Function GerarSequencialTabela(cnxConexao As ADODB.Connection, cNomeTabela As String, Optional dData As Date) As Collection
On Error GoTo skdjskj

Dim nProximoValor As Double
Dim cmCommand As New ADODB.Command
Dim clRetorno As New Collection
With cmCommand
    .CommandType = adCmdStoredProc
    .CommandText = "GerarNovoSequencialTabela"
    .Parameters.Append .CreateParameter("@cNomeTabela", adVarChar, adParamInput, 100, cNomeTabela)
    .Parameters.Append .CreateParameter("@Data", adDate, adParamInput, 8, dData)
    .Parameters.Append .CreateParameter("@nValor", adBigInt, adParamOutput)
    .Parameters.Append .CreateParameter("@nIndiceSequenciamento", adBigInt, adParamOutput)
    Set .ActiveConnection = cnxConexao
    .Execute
End With


clRetorno.Add cmCommand.Parameters("@nValor").Value, "Valor"
clRetorno.Add cmCommand.Parameters("@nIndiceSequenciamento").Value, "IndiceSequenciamento"

Set GerarSequencialTabela = clRetorno

Exit Function
skdjskj:
MsgBox Err.Description

End Function

Public Function Atendimento_GravarCotacao(dDaoDinnamus As DAO_DinnamuS.conexao, nValorLiquido As Currency, nCodigo As Double, Optional dData As Date, Optional bGerarSequencial As Boolean, Optional nLoja As Integer) As Boolean
On Error GoTo skdjskj
Dim bRetorno As Boolean

If dDaoDinnamus.GetObjetoConexao.State = 0 Then
   dDaoDinnamus.AbrirConexaoUniversal True
End If
With dDaoDinnamus

    If Not .IniciarTransaction() Then Exit Function
    
    bRetorno = Atendimento_GravarCotacao_Acao(dDaoDinnamus, nCodigo, nValorLiquido, dData, bGerarSequencial, nLoja)
    
    If bRetorno Then
       .GravarTransacao
    Else
       .DefazerTransacao
    End If
    
    Atendimento_GravarCotacao = bRetorno
End With

Exit Function
skdjskj:
MsgBox Err.Description
End Function

Private Function Atendimento_GravarCotacao_Acao(dDaoDinnamus As DAO_DinnamuS.conexao, nCodigo As Double, nValorLiquido As Currency, Optional dData As Date, Optional bGerarSequencial As Boolean, Optional nLoja As Integer) As Boolean
On Error GoTo skdjskj

Dim nCodigoCotacao As Double
Dim cStringSQLComplementar As String

If bGerarSequencial Then
    Dim clRetorno As New Collection
    Set clRetorno = GerarSequencialTabela(dDaoDinnamus.GetObjetoConexao, "dadosorc-lj:" & nLoja, dData)
    
    If clRetorno("Valor") <= 0 Then Exit Function
    
    cStringSQLComplementar = ",CodigoCotacao=" & clRetorno("Valor") & ",CodigoOrcamento=" & clRetorno("IndiceSequenciamento")
    
End If

If Not dDaoDinnamus.ExecutaSQL("update dadosorc set feito='S',Recebido='N' " & cStringSQLComplementar & " where Codigo=" & nCodigo) Then Exit Function
  

If Not descontoAtacadoRetearItem(nCodigo, dDaoDinnamus.GetObjetoConexao) Then Exit Function

Atendimento_GravarCotacao_Acao = True

Exit Function
skdjskj:
MsgBox Err.Description
End Function

Function Atendimento_VerificarIndiceSequenciamento(dDaoCon As DAO_DinnamuS.conexao, bIndicePorData As Boolean, Optional dData As Date) As Double
On Error GoTo kdjskdjk
Dim rstTmp As ADODB.Recordset

If bIndicePorData Then
   Set rstTmp = dDaoCon.GerarResultSet("select  isnull(datediff (day,min(data),'" & Format(dData, "mm/dd/yy") & "'),0)+1 IndiceSequenciamento from sequencial where nometabela='dadosorc-lj:" & Form1.lojaAtual.Recordset!Codigo & "'")
   
   Atendimento_VerificarIndiceSequenciamento = rstTmp!IndiceSequenciamento
   
    
Else
    Set rstTmp = dDaoCon.GerarResultSet("select IndiceSequenciamento from Sequencial where nometabela='dadosorc-lj:" & Form1.lojaAtual.Recordset!Codigo & "'")
    With rstTmp
         If .RecordCount > 0 Then
            Atendimento_VerificarIndiceSequenciamento = !IndiceSequenciamento
         Else
            Atendimento_VerificarIndiceSequenciamento = dDaoCon.GerarResultSet("select IDENT_CURRENT('Sequencial') Sequencial")!Sequencial
         End If
    End With
End If
Exit Function
kdjskdjk:
MsgBox Err.Description

End Function

Function Atendimento_ConsultarCotacao_PeloSequencial(dDaoDinnamusConsultar As DAO_DinnamuS.conexao, nSequencia As Double, nIndiceSequenciamento As Double, nLoja As Integer) As Double
On Error GoTo skdfjsdkj

Dim rstTmp As ADODB.Recordset
Set rstTmp = dDaoDinnamusConsultar.GerarResultSet("select codigo from dadosorc where isnull(recebido,'')<>'G' and CodigoCotacao=" & nSequencia & " and CodigoOrcamento=" & nIndiceSequenciamento & " and loja=" & nLoja)

With rstTmp
    If .RecordCount > 0 Then
        Atendimento_ConsultarCotacao_PeloSequencial = !Codigo
    Else
        Atendimento_ConsultarCotacao_PeloSequencial = -1
    End If
End With

Exit Function
skdfjsdkj:
MsgBox Err.Description

End Function

Public Function VerificarUsuarioPodeConsultaMovAnterior() As Boolean
On Error GoTo skdfjskjd

If VerificaAcesso("ConsultarMovAnterior", , , "Consultar Movimento Anterior") = 0 Then
    MsgBox "Usuário não autorizado a realizar consulta em movimentos anteriores", vbInformation
Else
    VerificarUsuarioPodeConsultaMovAnterior = True
End If


Exit Function
skdfjskjd:
MsgBox Err.Description

End Function


Public Function Atendimento_VerificarSequencial(dDaoCnx As DAO_DinnamuS.conexao, nCodigo As Double) As Collection
On Error GoTo sdkjsk
Dim clRetorno As New Collection
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dDaoCnx.GerarResultSet("select isnull(codigocotacao,0) CodigoCotacao ,isnull(codigoorcamento,0) CodigoOrcamento from dadosorc where codigo=" & nCodigo)
With rstTmp
     If .RecordCount > 0 Then
        clRetorno.Add .Fields("CodigoCotacao").Value, "Sequencial"
        clRetorno.Add .Fields("CodigoOrcamento").Value, "IndicedDeSequenciamento"
     End If
End With

Set Atendimento_VerificarSequencial = clRetorno


Exit Function
sdkjsk:
MsgBox Err.Description
End Function
Public Function Atendimento_DesfazerFinanceiro(nCodigoVenda As Double, nLoja As Integer) As Boolean
On Error GoTo asdjskdjk

If AbrirConexaoUniversal(True) Then
    cnConexaoUniversal.BeginTrans
    If Atendimento_DesfazerFinanceiro_Acao(nCodigoVenda, nLoja) Then
       cnConexaoUniversal.CommitTrans
       Atendimento_DesfazerFinanceiro = True
    Else
       cnConexaoUniversal.RollbackTrans
    End If
    FechaConexaoUniversal , True
End If

Exit Function
asdjskdjk:
MsgBox Err.Description
Resume Next

End Function

Public Function Atendimento_DesfazerFinanceiro_Acao(nCodigoVenda As Double, nLoja As Integer) As Boolean
On Error GoTo asdjskdjk


If Not Atendimento_ExcluirCrediario(nCodigoVenda, nLoja) Then
   Exit Function
End If

If Not Atendimento_ExcluirVendaCartao(nCodigoVenda, nLoja) Then
   Exit Function
End If

If Not Atendimento_ExcluirCheques(nCodigoVenda, nLoja) Then
   Exit Function
End If

cnConexaoUniversal.Execute "delete from pagtoorc where codigo=" & nCodigoVenda

cnConexaoUniversal.Execute "delete from parcorc where codigo=" & nCodigoVenda

Atendimento_DesfazerFinanceiro_Acao = True

Exit Function
asdjskdjk:
MsgBox Err.Description
End Function


Function descontoAtacadoRetearItem(CodigoVenda As Double, Cnx As ADODB.Connection) As Boolean
On Error GoTo kjskjdks

Dim rstTmp As New ADODB.Recordset

Cnx.Execute "update itensorc set precoatacadoitem=null,descatacadoitem=null where codigo=" & CodigoVenda

Set rstTmp = ListarDescontoAtacado(CodigoVenda, Cnx)
If rstTmp.RecordCount > 0 Then
    Dim IoIdunico As Double
    Dim CpCodigo As Double
    Dim IOQuantidade As Currency
    Dim nTotalItem As Currency
    Dim DescontoAtacado As Currency, PrecoAtacado As Currency, TotalAtacadoItem As Currency
    Dim cSQL As String
    Dim nTotalDescRatedoNoItem  As Currency
         Dim nTotalRateado As Currency
         Dim TotalDoItem As Currency
    Dim cCor As String
    While Not rstTmp.EOF
         
         
         IoIdunico = rstTmp.Fields("idunico").Value
         CpCodigo = rstTmp.Fields("codigo").Value
         'IOQuantidade = rstTmp.Fields("quantidade").Value
         DescontoAtacado = rstTmp.Fields("diferenca").Value
         PrecoAtacado = rstTmp.Fields("precosubstituto").Value
         cCor = rstTmp.Fields("codcor").Value
         
         Dim rstTmpItensOrcComDesconto As ADODB.Recordset
         If IoIdunico > 0 Then
            Set rstTmpItensOrcComDesconto = Cnx.Execute("select io.idunico, io.total,io.quantidade,total from itensorc io where codigo=" & CodigoVenda & " and idunico=" & IoIdunico & " group by io.idunico, io.total,io.quantidade")
         ElseIf CpCodigo > 0 Then
            Set rstTmpItensOrcComDesconto = Cnx.Execute("select io.idunico, io.total,io.quantidade,total  from itensorc io where codigo=" & CodigoVenda & " and codprod in (select ig.chaveunica from cadproduto cp, itensgradeproduto ig where cp.chaveunica=ig.codigo and cp.codigo=" & CpCodigo & ") and io.codcor='" & cCor & "' group by io.idunico, io.total,io.quantidade")
         End If
         If rstTmpItensOrcComDesconto.RecordCount > 0 Then
              rstTmpItensOrcComDesconto.MoveFirst
              
              TotalDoItem = 0
              While Not rstTmpItensOrcComDesconto.EOF
                     TotalDoItem = TotalDoItem + rstTmpItensOrcComDesconto.Fields("total").Value
                     rstTmpItensOrcComDesconto.MoveNext
              Wend
              
              rstTmpItensOrcComDesconto.MoveFirst
              
              nTotalRateado = 0
              While Not rstTmpItensOrcComDesconto.EOF
              
              
                 nTotalDescRatedoNoItem = Round2(DescontoAtacado * (rstTmpItensOrcComDesconto.Fields("total").Value / TotalDoItem), 2)
                           
                 cSQL = "update itensorc set descatacadoitem=" & Replace(nTotalDescRatedoNoItem, ",", ".") & ",precoatacadoitem=" & Replace(PrecoAtacado, ",", ".") & " where idunico =" & rstTmpItensOrcComDesconto.Fields("idunico").Value
                     
                 Cnx.Execute cSQL
                 
                 nTotalRateado = nTotalRateado + nTotalDescRatedoNoItem
            
                 rstTmpItensOrcComDesconto.MoveNext
              Wend
              Dim nDifDateio As Currency
              nDifDateio = DescontoAtacado - nTotalRateado
                 
              If nDifDateio <> 0 Then
                 rstTmpItensOrcComDesconto.MoveFirst
                 cSQL = "update itensorc set descatacadoitem=descatacadoitem  " & IIf(nDifDateio > 0, "+", "-") & Replace(Abs(nDifDateio), ",", ".") & " where idunico =" & rstTmpItensOrcComDesconto.Fields("idunico").Value
              End If
              
         End If
                    
         rstTmp.MoveNext
    Wend
Else
    Cnx.Execute "update itensorc set descatacadoitem=null,precoatacadoitem=null where codigo=" & CodigoVenda
End If


descontoAtacadoRetearItem = True

Exit Function
kjskjdks:
MsgBox Err.Description
End Function


Function ListarDescontoAtacado(CodigoVenda As Double, Cnx As ADODB.Connection) As ADODB.Recordset
On Error GoTo skdjskj

Dim SQL As String
SQL = "select io.codcor , 0 idunico, cp.codigo , cp.nome,(select distinct c.descricao from cores c where c.codigo=io.codcor) grade, Sum(io.Quantidade) quantidade_vendida, itp.precovenda preco_vendido, " & _
     "sum(io.total) total,cp.qtparatabelasubstituta,cp.tabelasubstituta, " & _
    "itp.precovenda precosubstituto, " & _
    "isnull(itp.precovenda,0) *sum(io.quantidade) totalsubstituto, " & _
    "sum(io.total)- isnull(itp.precovenda,0) *sum(io.quantidade) diferenca " & _
"From " & _
 "itensorc io, " & _
     "itensgradeproduto ig, cadproduto cp,  " & _
   " itenstabelapreco itp, tabeladepreco tp " & _
"Where " & _
   "  cp.chaveunica=ig.codigo and " & _
   " io.codprod = ig.chaveunica and " & _
     "io.codigo=  " & CodigoVenda & "   and tp.chaveunica=itp.codigo and " & _
    "tp.Codigo = cp.tabelasubstituta And io.codprod = itp.CodigoProduto and " & _
 "io.codprod = itp.CodigoProduto and " & _
 "io.tabela  in ( case when isnull(cp.tabelabaseatacado,0) = 0 then " & _
         "'' else (case when isnull(cp.tabelabaseatacado,0)=-1 " & _
        "then io.tabela else (select tp3.descricao " & _
             "from tabeladepreco tp3 where tp3.codigo=cp.tabelabaseatacado) end) " & _
      "end )   and isnull(cp.desc_atacado_cor,0)=1 " & _
   "group by  cp.codigo,cp.nome, io.codcor, " & _
    "cp.qtparatabelasubstituta , cp.tabelasubstituta, itp.precovenda, itp.precovenda " & _
      "Having Sum(io.Quantidade) >= cp.qtparatabelasubstituta " & _
"Union "
SQL = SQL & _
 "select  '' cor, io.idunico,cp.codigo, cp.nome,isnull(ig.cor,'') + ' '+ ig.tamanho grade, Sum(io.Quantidade) quantidade_vendida, itp.precovenda preco_vendido, " & _
"     sum(io.total) total,cp.qtparatabelasubstituta,cp.tabelasubstituta, " & _
    "itp.precovenda precosubstituto, " & _
    "isnull(itp.precovenda,0) *sum(io.quantidade) totalsubstituto, " & _
    "sum(io.total)- isnull(itp.precovenda,0) *sum(io.quantidade) diferenca " & _
"From " & _
 "itensorc io, " & _
     "itensgradeproduto ig, cadproduto cp, " & _
    "itenstabelapreco itp, tabeladepreco tp " & _
"Where " & _
     "cp.chaveunica=ig.codigo and " & _
    "io.codprod = ig.chaveunica and " & _
     "io.codigo=  " & CodigoVenda & "   and tp.chaveunica=itp.codigo and " & _
    "tp.Codigo = cp.tabelasubstituta And io.codprod = itp.CodigoProduto and " & _
 "io.codprod = itp.CodigoProduto and " & _
 "io.tabela  in ( case when isnull(cp.tabelabaseatacado,0) = 0 then " & _
         "'' else (case when isnull(cp.tabelabaseatacado,0)=-1 " & _
        "then io.tabela else (select tp3.descricao " & _
             "from tabeladepreco tp3 where tp3.codigo=cp.tabelabaseatacado) end) " & _
      "end )   and isnull(cp.desc_atacado_cor,0)=0 " & _
   "group by io.idunico, cp.codigo,cp.nome, ig.chaveunica,ig.cor,ig.tamanho, " & _
    "cp.qtparatabelasubstituta , cp.tabelasubstituta, itp.precovenda, itp.precovenda " & _
      "Having Sum(io.Quantidade) >= cp.qtparatabelasubstituta "


Dim rstTmp As ADODB.Recordset



Set rstTmp = Cnx.Execute(SQL)

Set ListarDescontoAtacado = rstTmp

Exit Function

skdjskj:
MsgBox Err.Description

End Function


Function getConexao() As ADODB.Connection



End Function

