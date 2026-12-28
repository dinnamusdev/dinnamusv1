Attribute VB_Name = "MetodosDeVendaECrediario"
Function AtualizaSituacaoDuplicata(nCodigoDuplicata As Long, nDoc As String, cDigito As String, _
                                   dDataPagamento As Date, nValorPago As Currency, nJuros As Currency, _
                                   nValorComJuros As Currency, nValorSemJuros As Currency, nSaldoRestante As Currency, _
                                   dDataPagamentoRestante As Date, dVencimento As Date, cIdRecebimento As String) As Boolean
On Error GoTo dfdsdksl

Dim cStringSQL As String

cStringSQL = "insert into baixarec " & _
"(codigo,titulo,digito,datapagamento,valorpago,valorjuros,valorcomjuros,valorsemjuros,vencimento,idrecebimento) values " & _
"(" & nCodigoDuplicata & ",'" & nDoc & "','" & cDigito & "','" & Format(dDataPagamento, "mm/dd/yy") & "'," & _
Replace(CStr(nValorPago), ",", ".") & "," & Replace(CStr(nJuros), ",", ".") & "," & _
Replace(CStr(nValorComJuros), ",", ".") & "," & Replace(CStr(nValorSemJuros), ",", ".") & ",'" & Format(dVencimento, "mm/dd/yy") & "','" & cIdRecebimento & "')"

cnConexaoUniversal.Execute cStringSQL

cStringSQL = "update areceber set situacao='" & IIf(nSaldoRestante > 0, "A", "Q") & "',valorrestante=" & Replace(CStr(nSaldoRestante), ",", ".") & ",dataresto='" & Format(dDataPagamentoRestante, "mm/dd/yy") & "' where codigo=" & nCodigoDuplicata & " and digito='" & cDigito & "'"

cnConexaoUniversal.Execute cStringSQL
        
         


AtualizaSituacaoDuplicata = True

Exit Function
dfdsdksl:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "AtualizaSituacaoDuplicata", vbInformation


End Function
Function ObtemIDBaixaRec(cIdRecebimento As String) As String
On Error GoTo djsdkjsk

Dim cStringSQL As String

cStringSQL = "select chaveunica from baixarec where idrecebimento='" & cIdRecebimento & "'"

ObtemIDBaixaRec = cnConexaoUniversal.Execute(cStringSQL)!chaveunica

Exit Function
djsdkjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "ObtemIDBaixaRec", vbInformation

End Function

Function Cria_Dadosorc_Recebimento_Crediario(nCodigoOrcamento As Long, nCodCaixa As Integer, nObjetoCaixa As Integer, cControleCX As String, cNumeroDOC_Parcela As String) As Boolean
 On Error GoTo dkjsdkjs
    
Dim cStringSQL As String

cStringSQL = "update dadosorc set feito='S',recebido='R',codcaixa=" & nCodCaixa & ",objetocaixa=" & nObjetoCaixa & ",controlecx='" & cControleCX & "', innomeorc='" & cNumeroDOC_Parcela & "-R' where codigo=" & nCodigoOrcamento

cnConexaoUniversal.Execute cStringSQL

Cria_Dadosorc_Recebimento_Crediario = True

Exit Function
dkjsdkjs:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Cria_Dadosorc_Recebimento_Crediario ", vbInformation


End Function


Function Atendimento_RetornaNomeMovimentacao(nCodigoMov As Integer) As Variant
On Error GoTo dkfjdkj

Dim cStringSQL As String

cStringSQL = "select tipo + '_' + descricao as mov from tipomovestoque where codigo=" & nCodigoMov

Atendimento_RetornaNomeMovimentacao = Split(cnConexaoUniversal.Execute(cStringSQL)!mov, "_")

Exit Function
dkfjdkj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_RetornaNomeMovimentacao", vbInformation
 

End Function

Public Function Atendimento_CriaDetalheMovimentacao(nCodigoMovimentacao As Integer, nCodigoTransferencias As Long, nLojaRec As Integer) As Long
On Error GoTo dfkdjfkdj
Dim nCodigoMovimentacaoRetorno As Long
Dim cStringSQL As String
  
   
'Cria a detalhe da movimentação
aRetonoDadosTipoMov = Atendimento_RetornaNomeMovimentacao(nCodigoMovimentacao)

cStringSQL = "insert into dadosmoviestoque (feito,codmov,tipomov,nomemov,loja,data,codigovenda) " & _
                  "values ('S'," & nCodigoMovimentacao & ",'" & aRetonoDadosTipoMov(0) & "','" & aRetonoDadosTipoMov(1) & _
                  "'," & nLojaRec & ",'" & Format(Date, "mm/dd/yy") & "'," & nCodigoTransferencias & ")"
cnConexaoUniversal.Execute cStringSQL

 
cStringSQL = "select top 1 codigo from dadosmoviestoque where codigovenda=" & nCodigoTransferencias & " and codmov=" & nCodigoMovimentacao & " order by codigo desc"

Atendimento_CriaDetalheMovimentacao = cnConexaoUniversal.Execute(cStringSQL)!Codigo

  

Exit Function
dfkdjfkdj:

MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_CriaDetalheMovimentacao", vbInformation
 
End Function
Public Function Atendimento_RegistraItensMovEstoque(nCodigoMovimentacao As Long, nCodigoProduto As Long, cCodMov As String, cNomeMovimentacao As String, cTipoMov As String, dData As Date, nQuantidade As Currency, nLoja As Integer) As Boolean
On Error GoTo dkjfdkjfkd

Dim cStringSQL As String
  
 cStringSQL = "insert into ItensMovEstoque (codigo,codprod,codmov,nomemov,tipomov,data,quantidade,loja) values ( " & _
             nCodigoMovimentacao & "," & nCodigoProduto & ",'" & cCodMov & "','" & cNomeMovimentacao & "','" & cTipoMov & "'," & _
             "'" & Format(dData, "mm/dd/yy") & "'," & nQuantidade & "," & nLoja & ")"

cnConexaoUniversal.Execute cStringSQL

Atendimento_RegistraItensMovEstoque = True


Exit Function
dkjfdkjfkd:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_ItensMovEstoque", vbInformation

End Function
Function Atendimento_Estorno(nCodigoVenda As Long, nLoja As Integer, rstData1 As ADODB.Recordset, rstItensADevolver As ADODB.Recordset) As Boolean
On Error GoTo djfkdjk

 Dim nCodigoMovEstoque As Long
 Dim nCodigoMovEstorno  As Long
 Dim nCodprodMov As Long
 Dim nQuantMov As Currency
 
 
 
 nCodigoMovEstoque = Atendimento_CriaDetalheMovimentacao(11, nCodigoVenda, nLoja)
 If nCodigoMovEstoque = 0 Then Exit Function

 If rstItensADevolver.RecordCount > 0 Then
     nCodigoMovEstorno = Atendimento_CriaDetalheMovimentacao(14, nCodigoVenda, nLoja)
      If nCodigoMovEstorno = 0 Then Exit Function
 End If
 
 With rstData1
     If .RecordCount > 0 Then
        .MoveFirst
         While Not .EOF
             nQuantMov = !quantidade
             nCodprodMov = !CodProd
             nCodprod = !CodProd
             cDescricao = !descricao
             nQuant = !quantidade
             nPreco = !Preco
             nTotal = !Total
             cCodCor = !codcor
             CCodTam = !codtam
             cNomeCor = !nomecor
             cUnidade = !unidade
             If Not Atendimento_BaixaEstoque(nCodprodMov, nQuantMov, "E") Then
                Exit Function
             End If
             If Not Atendimento_RegistraItensMovEstoque(nCodigoMovEstoque, nCodprodMov, 11, _
                                                          "Entrada por Estorno", "E", Date, CCur(nQuant), nLoja) Then
                Exit Function
             End If
              
             .MoveNext
         Wend
     End If
 End With
' Em caso de extorno do trocas
 With rstItensADevolver
      If .RecordCount > 0 Then
         .MoveFirst
        While Not .EOF
                   nQuantMov = !quantidade
                   nCodprodMov = !CodProd
                   nCodprod = !CodProd
                   cDescricao = !descricao
                   nQuant = !quantidade
                   nPreco = !Preco
                   nTotal = !Total
                   cCodCor = !codcor
                   CCodTam = !codtam
                   cNomeCor = !nomecor
                   cUnidade = !unidade
                   
                   If Not Atendimento_BaixaEstoque(CDbl(nCodprodMov), CCur(nQuant), "S") Then
                      Exit Function
                   End If
                   
                   
                   If Not Atendimento_RegistraItensMovEstoque(nCodigoMovEstorno, nCodprodMov, 14, _
                                                          "Estorno de Troca", "S", Date, CCur(nQuant), nLoja) Then
                      Exit Function
                   End If
                   
                   
                 .MoveNext
         Wend
     End If
End With


If Not Atendimento_ExcluirCrediario(nCodigoVenda, nLoja) Then
   Exit Function
End If
  

If Not Atendimento_ExcluirCaixa(nCodigoVenda, nLoja) Then
   Exit Function
End If

If Not Atendimento_ExcluirCheques(nCodigoVenda, nLoja) Then
   Exit Function
End If

If Not Atendimento_ExcluirVendaCartao(nCodigoVenda, nLoja) Then
   Exit Function
End If

If Not Atendimento_ExcluirDadosorc(nCodigoVenda) Then
   Exit Function
End If
 


 
Atendimento_Estorno = True




Exit Function
djfkdjk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_Estorno", vbInformation
 
End Function
Function Atendimento_ExcluirDadosorc(nCodigoVenda As Long) As Boolean
On Error GoTo skfjskdjsk

Dim cStringSQL As String

cStringSQL = "DELETE FROM DADOSORC WHERE CODIGO=" & nCodigoVenda

cnConexaoUniversal.Execute cStringSQL

Atendimento_ExcluirDadosorc = True

Exit Function
skfjskdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_ExcluirDadosorc", vbInformation

End Function

Function Atendimento_ExcluirVendaCartao(nCodigoVenda As Long, nLoja As Integer, Optional cCodigoRecebimentoOs As String) As Boolean
On Error GoTo skfjskdjsk

Dim cStringSQL As String

cStringSQL = "DELETE FROM VENDASCARTAO WHERE DOC='" & IIf(Len(Trim(cCodigoRecebimentoOs)) = 0, nCodigoVenda, cCodigoRecebimentoOs) & "' and loja=" & nLoja

cnConexaoUniversal.Execute cStringSQL

Atendimento_ExcluirVendaCartao = True

Exit Function
skfjskdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_ExcluirVendaCartao", vbInformation

End Function

Function Atendimento_ExcluirCheques(nCodigoVenda As Long, nLoja As Integer, Optional cCodigoRecebimentoOs As String) As Boolean
On Error GoTo skfjskdjsk

Dim cStringSQL As String

cStringSQL = "delete from cheques where numero='" & IIf(Len(Trim(cCodigoRecebimentoOs)) = 0, nCodigoVenda, cCodigoRecebimentoOs) & "' and loja=" & nLoja

cnConexaoUniversal.Execute cStringSQL

Atendimento_ExcluirCheques = True

Exit Function
skfjskdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_ExcluirCheques", vbInformation

End Function

Function Atendimento_ExcluirCaixa(nCodigoVenda As Long, nLoja As Integer, Optional cCodigoRecebimentoOs As String) As Boolean
On Error GoTo skfjskdjsk

Dim cStringSQL As String

cStringSQL = "DELETE FROM CAIXA where codigoorc='" & IIf(Len(Trim(cCodigoRecebimentoOs)) = 0, nCodigoVenda, cCodigoRecebimentoOs) & "' and loja=" & nLoja

cnConexaoUniversal.Execute cStringSQL

Atendimento_ExcluirCaixa = True

Exit Function
skfjskdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_ExcluirCaixa", vbInformation

End Function
Function Atendimento_ExcluirCrediario(nCodigoVenda As Long, nLoja As Integer, Optional cCodigoRecebimentoOs As String) As Boolean
On Error GoTo sdjskdsk

Dim cStringSQL As String

cStringSQL = "delete from areceber where titulo='" & IIf(Len(Trim(cCodigoRecebimentoOs)) = 0, nCodigoVenda, cCodigoRecebimentoOs) & "' and loja=" & nLoja

cnConexaoUniversal.Execute cStringSQL

Atendimento_ExcluirCrediario = True

Exit Function
sdjskdsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_ExcluirCrediario", vbInformation

End Function
Function Atendimento_BaixaEstoque(nCodigoProduto As Long, nEstoque As Currency, cTipoMovimentacao As String) As Boolean
On Error GoTo sdhsdhsj

Dim cStringSQL As String
Dim nEstoqueAtual As Currency
Dim nNovoEstoque As Currency
Dim tmp_recordset As ADODB.Recordset

cStringSQL = "select estoqueinicial  from itensgradeproduto where chaveunica=" & nCodigoProduto

Set tmp_recordset = cnConexaoUniversal.Execute(cStringSQL)

With tmp_recordset

    If IsNull(!estoqueinicial) Then
        nNovoEstoque = nEstoque * IIf(cTipoMovimentacao = "S", -1, 1)
    Else
        If cTipoMovimentacao = "S" Then
           nNovoEstoque = !estoqueinicial - nEstoque
        Else
           nNovoEstoque = !estoqueinicial + nEstoque
        End If
    End If

End With

cStringSQL = "update itensgradeproduto set estoqueinicial =" & Replace(CStr(nNovoEstoque), ",", ".") & " where chaveunica=" & nCodigoProduto

cnConexaoUniversal.Execute cStringSQL

Atendimento_BaixaEstoque = True

Exit Function
sdhsdhsj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_ItensMovEstoque", vbInformation
 
End Function

Public Function BaixaEstoque(cParametroAntigo As String, rstItemsABaixar As ADODB.Recordset, nCodigoVenda As Long, nCodigoMovimentacao As Integer, cNomeMovimentacao As String, cTipoMovimentacao As String, nLoja As Integer) As Boolean
On Error GoTo Erro

 
Dim nCodigoMov As Long
Dim nCodigoProduto As Long
Dim nQuantidade As Currency

nCodigoMov = Atendimento_CriaDetalheMovimentacao(nCodigoMovimentacao, nCodigoVenda, nLoja)

If nCodigoMov = 0 Then Exit Function

With rstItemsABaixar
    If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
            
            nCodigoProduto = !CodProd
            nQuantidade = !quantidade
             
            If Not Atendimento_RegistraItensMovEstoque(nCodigoMov, nCodigoProduto, CStr(nCodigoMovimentacao), cNomeMovimentacao, cTipoMovimentacao, Date, nQuantidade, nLoja) Then
               Exit Function
            End If
            
            If Not Atendimento_BaixaEstoque(nCodigoProduto, nQuantidade, cTipoMovimentacao) Then
               Exit Function
            End If
             
            .MoveNext
        Wend
    Else
       bRetornoBaixa = False
    End If
End With

If cnConexaoUniversal.Errors.Count > 0 Then Exit Function
 
BaixaEstoque = True

 
Exit Function
Erro:
MsgBox "Nao foi possivel realizar a movimentação de Estoque ." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & "Detalhes: " & Err.Description, ""), vbCritical, "Automação DinnamuS"
 

End Function

Function Atendimento_TransformaCotacaoEmVenda(nCodigoCotacao As Double, nValorCotacao As Currency, cControleCX As String, _
                                             nCodCaixa As Integer, nObjetoCaixa As Integer, nCodigoVendedor As Integer, _
                                             cNomeVendedor As String, nCodigoCliente As Long, cNomeCliente As String, _
                                             cDesconto As String, cPercDesconto As String, cTotalBruto As String) As Boolean
On Error GoTo dkjdjkfdk

  
         

Dim cStringSQL As String
 
cStringSQL = "update dadosorc set recebido='S', feito='S',  " & _
                            "controlecx='" & cControleCX & "', codcaixa=" & nCodCaixa & ",objetocaixa=" & nObjetoCaixa & ", valor=" & Replace(nValorCotacao, ",", ".") & _
                            ",codcliente=" & nCodigoCliente & ",cliente='" & Left(cNomeCliente, 100) & "',desconto=" & Replace(IIf(Len(Trim(cDesconto)) = 0, "0", cDesconto), ",", ".") & ",percdesc=" & Replace(IIf(Len(Trim(cDesconto)) = 0, "0", cDesconto), ",", ".") & _
                            ",codvendedor ='" & nCodigoVendedor & "',vendedor='" & cNomeVendedor & "',totalbruto=" & Replace(cTotalBruto, ",", ".") & "   where codigo =" & nCodigoCotacao
 
 
cnConexaoUniversal.Execute cStringSQL
 
Atendimento_TransformaCotacaoEmVenda = True

Exit Function

dkjdjkfdk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_TransformaCotacaoEmVenda", vbInformation
 


End Function


Function Atendimento_RegistraOcorrenciaCaixa(cDescricao As String, cTipo As String, cConta As String, _
                                    cInicio As String, dData As Date, nLoja As Integer, _
                                    nValor As Currency, cCodigoOrc As String, nCodCaixa As Integer, _
                                     cObjetoCaixa As String, cControleCX As String, Optional cNumeroDup As String, Optional cNumeroParcDup As String) As Boolean
On Error GoTo dfkjdkj


Dim cStringSQL As String
cStringSQL = "insert into caixa ( descricao,tipo,conta,inicio,data,loja,valor,codigoorc,codcaixa,objetocaixa,controlecx,numero_duplicata,parcela_duplicata) values " & _
"('" & cDescricao & "','" & cTipo & "','" & cConta & "','" & cInicio & "','" & Format(dData, "mm/dd/yy") & "'," & nLoja & "," & Replace(CStr(nValor), ",", ".") & " ,'" & cCodigoOrc & "'," & nCodCaixa & ",'" & cObjetoCaixa & "','" & cControleCX & "','" & cNumeroDup & "','" & cNumeroParcDup & "' )"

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
                                    cCPFCliente As String, cNomeCliente As String, cTitular As String, cCPFtitular As String) As Boolean

On Error GoTo dsdjskdks


Dim cStringSQL As String

cStringSQL = "insert into cheques (numero,orc,parcela,depositar,emissao,valor,banco,conta,agencia1,numerocheque, " & _
                                   "codsituacao,situacao,datamov,loja,codcliente,cpfcliente,nomecliente,titular,cpftitular) values (  " & _
                                   "'" & cNumeroVenda & "','" & cOrc & "','" & cParcela & "','" & Format(dDepositar, "mm/dd/yy") & "','" & _
                                   Format(dEmissao, "mm/dd/yy") & "'," & Replace(nValor, ",", ".") & ",'" & cBanco & "','" & cConta & "','" & cAgencia1 & "'," & _
                                   "'" & cNumeroCheque & "','" & cCodSituacao & "','" & cSituacao & "','" & Format(dDataMov, "mm/dd/yy") & "'," & nLoja & "," & _
                                   "'" & cCodCliente & "','" & cCPFCliente & "','" & cNomeCliente & "','" & cTitular & "','" & cCPFtitular & "')"

cnConexaoUniversal.Execute cStringSQL
                                   
Atendimento_RegistraCheque = True
             
Exit Function
dsdjskdks:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_RegistraCheque", vbInformation
End Function
Function Atendimento_RegistraOcorrenciaInicialCheque(nNumero As Long, cCodSituacao As String, cNomeSituacao As String, dData As Date, nValor As Currency) As Boolean
On Error GoTo sdaksdjaks

Dim cStringSQL As String

cStringSQL = "insert into MoviSituCh (num,codsituacao1,nomesituacao,data,valor) values (" & nNumero & ",'" & cCodSituacao & "','" & cNomeSituacao & "','" & Format(dData, "mm/dd/yy") & "'," & Replace(nValor, ",", ".") & ")"


cnConexaoUniversal.Execute cStringSQL

Atendimento_RegistraOcorrenciaInicialCheque = True

Exit Function
sdaksdjaks:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_RegistraOcorrenciaInicialCheque", vbInformation

End Function
Function Atendimento_RegistraContasAReceber(cTitulo As String, cDigito As String, cCodCliente As String, CNOME As String, _
                                            cCodForma As String, cForma As String, nValor As Currency, nValorRestante As Currency, _
                                            dEmissao As Date, dVencimento As Date, dDataResto As Date, nTipo As Integer, _
                                            nIncidencia As Integer, nJuros As Currency, cSituacao As String, nLoja As Integer) As Boolean
On Error GoTo dkjakdja



Dim cStringSQL As String

cStringSQL = "insert into areceber (titulo,digito,codcliente,nome,codforma,forma,valor,valorrestante,emissao,vencimento," & _
                                   "dataresto,tipojuros,incidencia,juros,situacao,loja) values ('" & cTitulo & "'," & _
                                   "'" & cDigito & "','" & cCodCliente & "','" & CNOME & "','" & cCodForma & "','" & cForma & "'," & _
                                   Replace(nValor, ",", ".") & "," & Replace(nValorRestante, ",", ".") & ",'" & Format(dEmissao, "mm/dd/yy") & "','" & Format(dVencimento, "mm/dd/yy") & "', " & _
                                   "'" & Format(dDataResto, "mm/dd/yy") & "'," & nTipo & "," & nIncidencia & "," & Replace(CStr(nJuros), ",", ".") & ",'" & cSituacao & "'," & nLoja & ")"

cnConexaoUniversal.Execute cStringSQL

Atendimento_RegistraContasAReceber = True

Exit Function
dkjakdja:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_RegistraContasAReceber", vbInformation

End Function

Public Function Efetiva_Crediario(vIncidencia As Double, vJuros As Double, vTipo As String, cControleCX As String, Optional frmOwner As Form, Optional bOS As Boolean, Optional nIdRecebimento As Long) As Boolean
On Error GoTo Erro

If frmOwner Is Nothing Then Set frmOwner = Orcamento

With frmOwner
    
     
    
    If Not Atendimento_RegistraOcorrenciaCaixa("Orçamento Nº " & .datPrimaryrs.Recordset!Codigo, "Entrada", .data5.Recordset!forma, _
                        "P", Date, Form1.lojaAtual.Recordset!Codigo, .data5.Recordset!valor, Trim(CStr(.datPrimaryrs.Recordset!Codigo)) & IIf(bOS, "-" & Trim(CStr(nIdRecebimento)), ""), _
                        CInt(CodOperadorCaixa), cCodCaixa, .vCodigoControleCX) Then
 
       Exit Function 'Sai com Erro
    End If
    
    
    
    .data7.Recordset.MoveFirst
    While Not .data7.Recordset.EOF
        If .data7.Recordset!controle = .data5.Recordset!controle Then
        
        
          If Not Atendimento_RegistraContasAReceber(Trim(CStr(.datPrimaryrs.Recordset!Codigo)) & IIf(bOS, "-" & Trim(CStr(nIdRecebimento)), ""), .data7.Recordset!parcela, .txtfields(2), .dbcombo1, _
                                                 .data5.Recordset!codforma, .data5.Recordset!forma, .data7.Recordset!valor, _
                                                 .data7.Recordset!valor, Date, .data7.Recordset!Data, .data7.Recordset!Data, _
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
MsgBox "Erro ao efetivar as parcelas do cridiário." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & "Detalhes: " & Err.Description, ""), vbCritical, "Automação DinnamuS"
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
             !Destino = cDestino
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
             !Codigo = cOrcamento
             !parcela = nParcela
             !Data = dData
             !valor = nValor
             !controle = cControle
             !TIPO = cTipo
             !tipodoc = cTipoDoc
             !Destino = cDestino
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

          With frmOwner.datPrimaryrs.Recordset
               .AddNew
               !orc = cOrc & IIf(IsEmpty(cControle), "", "-" & cControle)
               !parcela = nParcela
               !depositar = dEmisao
               !depositar = dDepositar
               !valor = nValor
               !NomeCliente = cNomeCliente
               !titular = cTitular
               !cpftitular = cCPFCliente
               !cpfcliente = cCPFtitular
               !codcliente = cCodCliente
               !controle = cControle
               .Update
           End With
Exit Sub
skdjskj:
MsgBox Err.Description
Resume Next
End Sub



Function Atendimento_RegistraCartaoDeCredito(nCodigoVenda As Long, cDoc As String, dEmissao As Date, cNomeCartao As String, _
                                             nCodigoCartao As String, nNumeroParcelas As Integer, nValorNominal As Currency, nAvista As Integer, _
                                             nIntervalo As Integer, nPercentual As Currency, cNomeCliente As String, nLoja As Integer) As Boolean
On Error GoTo dkjdkfjk



Dim cStringSQL As String

cStringSQL = "insert into VendasCartao (codigovenda,doc,emissao,nomecartao,codigocartao,numerodeparcelas, " & _
                                       "valornominal,avista, intervalo, percentual,nomecliente,loja) values (" & _
                                        nCodigoVenda & ",'" & cDoc & "','" & Format(dEmissao, "mm/dd/yy") & "','" & cNomeCartao & "'," & nCodigoCartao & "," & _
                                        nNumeroParcelas & "," & nValorNominal & "," & nAvista & "," & nIntervalo & "," & _
                                        Replace(nPercentual, ",", ".") & ",'" & cNomeCliente & "'," & nLoja & ")"
                                       
cnConexaoUniversal.Execute cStringSQL


Atendimento_RegistraCartaoDeCredito = True


Exit Function
dkjdkfjk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_RegistraCartaoDeCredito", vbInformation
 
 
End Function
Function Atendimento_ParcelaCartaoDeCredito(nCodigoVenda As Long, nParcela As Integer, dVencimento As Date, nParcelaNominal As Currency, nValorCredito As Currency) As Boolean
On Error GoTo dsjkdsjk


Dim cStringSQL As String

        cStringSQL = "insert into ParcVendaCartao(codigovenda,parcela,vencimento,valor,credito) values (" & _
                     nCodigoVenda & "," & nParcela & ",'" & Format(dVencimento, "mm/dd/yy") & "'," & _
                     Replace(nParcelaNominal, ",", ".") & "," & Replace(nValorCredito, ",", ".") & ")"


cnConexaoUniversal.Execute cStringSQL

Atendimento_ParcelaCartaoDeCredito = True
         
Exit Function

dsjkdsjk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_RegistraParcelaCartaoDeCredito", vbInformation
 

End Function
Public Function Efetiva_Cartao(cControleCX As String, Optional frmOwner As Form, Optional bOS As Boolean, Optional nIdRecebimento As Long) As Boolean
On Error GoTo Erro
Dim tmp_recordset As ADODB.Recordset
Dim nCodigoVenda As Long
Dim nTotalParcelas As Integer
Dim nPerc As Currency
Dim interv As Integer
Dim nParcela As Integer
Dim dDiaVencimento As Date
Dim nParcelaNominal As Currency

If frmOwner Is Nothing Then Set frmOwner = Orcamento

With frmOwner
        If Not Atendimento_RegistraOcorrenciaCaixa("Orçamento Nº " & .datPrimaryrs.Recordset!Codigo, "Entrada", .data5.Recordset!forma, _
                        "P", Date, Form1.lojaAtual.Recordset!Codigo, .data5.Recordset!valor, Trim(CStr(.datPrimaryrs.Recordset!Codigo)) & IIf(bOS, "-" & Trim(CStr(nIdRecebimento)), ""), _
                        CInt(CodOperadorCaixa), CInt(cCodCaixa), .vCodigoControleCX) Then
 
            Exit Function 'Sai com Erro
         End If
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
                MsgBox "Erro no cadastro na forma de pagamento < " & UCase(descricao) & " >." & vbCrLf & _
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
                         If .data7.Recordset!Destino = "Cartao de Credito" And .data7.Recordset!controle = .data5.Recordset!controle Then
                            nTotalParcelas = nTotalParcelas + 1
                         End If
                         .data7.Recordset.MoveNext
                   Wend
                End If
                
                
                If Not Atendimento_RegistraCartaoDeCredito(nCodigoVenda, .txtfields(0), Date, .Cartoes.Recordset!nome, _
                                                    .data5.Recordset!Cartao, Replace(CStr(nTotalParcelas), ",", "."), Replace(CStr(.data5.Recordset!valor), ",", "."), _
                                                    IIf(.data5.Recordset!avista = "S", 1, 0), interv, nPerc, _
                                                    "", _
                                                    Form1.lojaAtual.Recordset!Codigo) Then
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
                dDataBase = Date
                nDiasInt = .Cartoes.Recordset!intervalo
                
                .data7.Recordset.MoveFirst
                .dtParcelas.Refresh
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
                                                            Round(nParcelaNominal - nParcelaNominal * Val(nPerc) / 100, 2)) Then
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
Resume Next
End Function


Public Function Efetiva_Cheque(cControleCX As String, Optional frmOwner As Form, Optional bOS As Boolean, Optional nIdRecebimento As Long) As Boolean
On Error GoTo Erro
Dim nChaveCheque As Integer
Dim cStringSQL As String
Dim tmp_recordset As ADODB.Recordset

If frmOwner Is Nothing Then Set frmOwner = Orcamento

With frmOwner
        If Not Atendimento_RegistraOcorrenciaCaixa("Orçamento Nº " & .datPrimaryrs.Recordset!Codigo, "Entrada", .data5.Recordset!forma, _
                        "P", Date, Form1.lojaAtual.Recordset!Codigo, .data5.Recordset!valor, Trim(CStr(.datPrimaryrs.Recordset!Codigo)) & IIf(bOS, "-" & Trim(CStr(nIdRecebimento)), ""), _
                        CInt(CodOperadorCaixa), CInt(cCodCaixa), .vCodigoControleCX) Then
 
            Exit Function 'Sai com Erro
         End If
     
    cStringSQL = IIf(bOS, "orc='" & .txtfields(0) & "-" & .data5.Recordset!controle & "'", "orc='" & .txtfields(0) & "-" & .data5.Recordset!controle & "'")
    ChequesOrc.datPrimaryrs.RecordSource = "select * from chequesorcamento where " & cStringSQL
    ChequesOrc.datPrimaryrs.Refresh
    .data7.Recordset.MoveFirst
    While Not .data7.Recordset.EOF
          If .data7.Recordset!controle = .data5.Recordset!controle Then
        
              If Not Atendimento_RegistraCheque(Trim(CStr(.datPrimaryrs.Recordset!Codigo)) & IIf(bOS, "-" & Trim(CStr(nIdRecebimento)), ""), CStr(ChequesOrc.datPrimaryrs.Recordset!chaveid), _
                                                IIf(IsNull(ChequesOrc.datPrimaryrs.Recordset!parcela), "", ChequesOrc.datPrimaryrs.Recordset!parcela), _
                                                .data7.Recordset!Data, Date, .data7.Recordset!valor, _
                                                IIf(IsNull(ChequesOrc.datPrimaryrs.Recordset!Banco), "", ChequesOrc.datPrimaryrs.Recordset!Banco), _
                                                IIf(IsNull(ChequesOrc.datPrimaryrs.Recordset!conta), "", ChequesOrc.datPrimaryrs.Recordset!conta), _
                                                IIf(IsNull(ChequesOrc.datPrimaryrs.Recordset!agencia1), "", ChequesOrc.datPrimaryrs.Recordset!agencia1), _
                                                IIf(IsNull(ChequesOrc.datPrimaryrs.Recordset!numerocheque), "", ChequesOrc.datPrimaryrs.Recordset!numerocheque), _
                                                "0", "A DEPOSITAR", _
                                                .data7.Recordset!Data, Form1.lojaAtual.Recordset!Codigo, .txtfields(2), _
                                                IIf(IsNull(ChequesOrc.datPrimaryrs.Recordset!cpfcliente), "", ChequesOrc.datPrimaryrs.Recordset!cpfcliente), _
                                                .dbcombo1, IIf(IsNull(ChequesOrc.datPrimaryrs.Recordset!titular), "", ChequesOrc.datPrimaryrs.Recordset!titular), _
                                               IIf(IsNull(ChequesOrc.datPrimaryrs.Recordset!cpftitular), "", ChequesOrc.datPrimaryrs.Recordset!cpftitular)) Then
                                                              
                 Exit Function
            End If
            
            Set tmp_recordset = cnConexaoUniversal.Execute("select chaveid from cheques where numero='" & Trim(CStr(.datPrimaryrs.Recordset!Codigo)) & IIf(bOS, "-" & Trim(CStr(nIdRecebimento)), "") & "' and orc='" & CStr(ChequesOrc.datPrimaryrs.Recordset!chaveid) & "'")
            If tmp_recordset.RecordCount > 0 Then
               nChaveCheque = tmp_recordset!chaveid
            Else
               Exit Function
            End If
            If Not Atendimento_RegistraOcorrenciaInicialCheque(CDbl(nChaveCheque), "0", "A Depositar", .data7.Recordset!Data, IIf(IsNull(ChequesOrc.datPrimaryrs.Recordset!valor), 0, ChequesOrc.datPrimaryrs.Recordset!valor)) Then
               Exit Function
            End If
            ChequesOrc.datPrimaryrs.Recordset.MoveNext
        End If
        .data7.Recordset.MoveNext
    Wend
End With

Efetiva_Cheque = True

Exit Function
Erro:
MsgBox "Erro ao efetivar as parcelas do(s) cheque(s)." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & "Detalhes: " & Err.Description, ""), vbCritical, "Automação DinnamuS"
Efetiva_Cheque = False
Resume Next
End Function

Public Function Efetiva_Dinheiro(cControleCX As String, Optional frmOwner As Form, Optional bObs As Boolean, Optional nIdRecebimento As Long) As Boolean
On Error GoTo Erro

If frmOwner Is Nothing Then Set frmOwner = Orcamento
  
With frmOwner
    .data7.Recordset.MoveFirst
    While Not .data7.Recordset.EOF
        If .data7.Recordset!controle = .data5.Recordset!controle Then
                
            nValor = .data7.Recordset!valor
            
            If Not Atendimento_RegistraOcorrenciaCaixa("Orçamento Nº " & .datPrimaryrs.Recordset!Codigo, "Entrada", .data5.Recordset!forma, _
                        "P", .data7.Recordset!Data, Form1.lojaAtual.Recordset!Codigo, CCur(nValor), Trim(CStr(.datPrimaryrs.Recordset!Codigo)) & IIf(bObs, "-" & Trim(CStr(nIdRecebimento)), ""), _
                        CInt(CodOperadorCaixa), cCodCaixa, cControleCX) Then
 
                Exit Function 'Sai com Erro
            End If
             
             
        End If
        .data7.Recordset.MoveNext
    Wend
End With

Efetiva_Dinheiro = True

Exit Function
Erro:
MsgBox "Erro ao efetivar as parcelas em dinheiro." & IIf(Form1.EoPai = "YNTSAU", vbCrLf & "Detalhes: " & Err.Description, ""), vbCritical, "Automação DinnamuS"
Efetiva_Dinheiro = False
Resume Next
End Function

Public Function VerificaVenda() As Boolean
On Error GoTo Erro
Dim nValorCaixa As Currency
Dim nValorFormas As Currency
Dim tmp_recordset As New ADODB.Recordset
Dim cStringSQLValidacao As String
With Orcamento
    
    'Soma Caixa
    
    cStringSQLValidacao = "SELECT PAGTOORC.FORMA  , SUM(PAGTOORC.VALOR) VALOR_FORMA , SUM(CAIXA.VALOR) VALOR_CAIXA FROM PAGTOORC " & _
                         "INNER JOIN CAIXA ON cast(PAGTOORC.CODIGO as varchar)=CAIXA.CODIGOORC AND PAGTOORC.FORMA=CAIXA.CONTA " & _
                         "Where Pagtoorc.Codigo = " & .datPrimaryrs.Recordset!Codigo & _
                         "GROUP BY PAGTOORC.FORMA"


     Set tmp_recordset = cnConexaoUniversal.Execute(cStringSQLValidacao)
     
     With tmp_recordset
          If .RecordCount = 0 Then Exit Function
          
          .MoveFirst
          While Not .EOF
                    nValorCaixa = IIf(IsNull(!VALOR_CAIXA), 0, !VALOR_CAIXA)
                    
                    nValorFormas = IIf(IsNull(!VALOR_FORMA), 0, !VALOR_FORMA)
                    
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
Resume Next
End Function


Function Atendimento_AtualizaLiquido_Custo_Itensorc(nIdItensorc As Long, nLiquido As Currency, nCusto As Currency, nCodigoVenda As Long, Optional nCodigoOp As Integer) As Boolean

On Error GoTo kskdjsk


Dim cStringSQL As String
Dim cNomeTabelaPagamento As String
Dim cNomeTabelaItens As String

If nCodigoOp = 0 Then
   cNomeTabelaPagamento = "pagtoorc"
Else
   cNomeTabelaPagamento = "pagtoservico"
End If

Dim rst_SomatariaFormas As Recordset
cStringSQL = "select case when forma = '1.1' then 'AV' ELSE 'AP' END TIPO ,SUM(valor) VALOR from " & cNomeTabelaPagamento & " where codigo=" & nCodigoVenda & _
            "GROUP BY case when forma = '1.1' then 'AV' ELSE 'AP' END"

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
        nPercAP = Round((nValorAP / nTotalFormas) * 100, 2)
        nPercAV = Round((nValorAV / nTotalFormas) * 100, 2)
        
        nCustoAP = nCusto * Round(nPercAP / 100, 2)
        nCustoAV = nCusto * Round(nPercAV / 100, 2)
        
        nLucroAP = nLiquido * Round(nPercAP / 100, 2) - nCustoAP
        
        nLucroAV = nLiquido * Round(nPercAV / 100, 2) - nCustoAV
        
        
     End If
End With

If nCodigoOp = 0 Then
    cNomeTabelaItens = "itensorc"
ElseIf nCodigoOp = 1 Then
       cNomeTabelaItens = "itensacrescentados"
ElseIf nCodigoOp = 2 Then
       cNomeTabelaItens = "servicosrealizados"
End If

cStringSQL = "update " & cNomeTabelaItens & " set liquido=" & Replace(nLiquido, ",", ".") & ",custo=" & Replace(nCusto, ",", ".") & ",custo_av=" & Replace(nCustoAV, ",", ".") & ",custo_ap=" & Replace(nCustoAP, ",", ".") & ",lucro_ap=" & Replace(nLucroAP, ",", ".") & ",lucro_av=" & Replace(nLucroAV, ",", ".") & " where idunico=" & nIdItensorc

cnConexaoUniversal.Execute cStringSQL

Atendimento_AtualizaLiquido_Custo_Itensorc = True

Exit Function
kskdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_AtualizaLiquido_Custo_Itensorc", vbInformation

End Function


Function Atendimento_Reabertura_OS(nCodigoVenda As Long) As Boolean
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
Function Atendimento_Excluir_Pagto_Servico(nCodigoRecebimento As Long, nIdRegistro As Long, cControleParcelas As String) As Boolean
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



