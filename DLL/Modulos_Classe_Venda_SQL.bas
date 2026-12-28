Attribute VB_Name = "Module3"
Function Atendimento_RegistraContasAReceber(cTitulo As String, cDigito As String, cCodCliente As String, CNOME As String, _
                                            cCodForma As String, cForma As String, nValor As Currency, nValorRestante As Currency, _
                                            dEmissao As Date, dVencimento As Date, dDataResto As Date, nTipo As Integer, _
                                            nIncidencia As Integer, nJuros As Currency, cSituacao As String, nLoja As Integer, Optional nIdRecBaixaMultipla As Long) As Boolean
On Error GoTo dkjakdja



Dim cStringSQL As String

cStringSQL = "insert into areceber (titulo,digito,codcliente,nome,codforma,forma,valor,valorrestante,emissao,vencimento," & _
                                   "dataresto,tipojuros,incidencia,juros,situacao,loja,CodigoOrc_BaixaMultipla) values ('" & cTitulo & "'," & _
                                   "'" & cDigito & "','" & cCodCliente & "','" & CNOME & "','" & cCodForma & "','" & cForma & "'," & _
                                   Replace(nValor, ",", ".") & "," & Replace(nValorRestante, ",", ".") & ",'" & Format(dEmissao, "mm/dd/yy") & "','" & Format(dVencimento, "mm/dd/yy") & "', " & _
                                   "'" & Format(dDataResto, "mm/dd/yy") & "'," & nTipo & "," & nIncidencia & "," & Replace(CStr(nJuros), ",", ".") & ",'" & cSituacao & "'," & nLoja & "," & nIdRecBaixaMultipla & ")"



Atendimento_RegistraContasAReceber = dDaoDinnamuS.ExecutaSQL(cStringSQL)

Exit Function
dkjakdja:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "Atendimento_RegistraContasAReceber", vbInformation

End Function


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
                                       



Atendimento_RegistraCartaoDeCredito = dDaoDinnamuS.ExecutaSQL(cStringSQL)


Exit Function
dkjdkfjk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "Atendimento_RegistraCartaoDeCredito", vbInformation
 
 
End Function
Function Atendimento_ParcelaCartaoDeCredito(nCodigoVenda As Long, nParcela As Integer, dVencimento As Date, nParcelaNominal As Currency, nValorCredito As Currency) As Boolean
On Error GoTo dsjkdsjk


Dim cStringSQL As String

        cStringSQL = "insert into ParcVendaCartao(codigovenda,parcela,vencimento,valor,credito) values (" & _
                     nCodigoVenda & "," & nParcela & ",'" & Format(dVencimento, "mm/dd/yy") & "'," & _
                     Replace(nParcelaNominal, ",", ".") & "," & Replace(nValorCredito, ",", ".") & ")"




Atendimento_ParcelaCartaoDeCredito = dDaoDinnamuS.ExecutaSQL(cStringSQL)
         
Exit Function

dsjkdsjk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "Atendimento_RegistraParcelaCartaoDeCredito", vbInformation
 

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


                                   
Atendimento_RegistraCheque = dDaoDinnamuS.ExecutaSQL(cStringSQL)
             
Exit Function
dsdjskdks:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "Atendimento_RegistraCheque", vbInformation
End Function
Function Atendimento_RegistraOcorrenciaInicialCheque(nNumero As Long, cCodSituacao As String, cNomeSituacao As String, dData As Date, nValor As Currency) As Boolean
On Error GoTo sdaksdjaks

Dim cStringSQL As String

cStringSQL = "insert into MoviSituCh (num,codsituacao1,nomesituacao,data,valor) values (" & nNumero & ",'" & cCodSituacao & "','" & cNomeSituacao & "','" & Format(dData, "mm/dd/yy") & "'," & Replace(nValor, ",", ".") & ")"

Atendimento_RegistraOcorrenciaInicialCheque = dDaoDinnamuS.ExecutaSQL(cStringSQL)

Exit Function
sdaksdjaks:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "Atendimento_RegistraOcorrenciaInicialCheque", vbInformation

End Function



Function Atendimento_ObterComissao_Atendente_RetornaPercentualPerfilComissao_Produto(nIdGradeProduto As Long, nCodigoVendedor As Integer, cNomeModulo As String)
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
Set rstTmp = dDaoDinnamuS.GerarResultSet(cStringSQL)
If rstTmp.RecordCount > 0 Then
   Atendimento_ObterComissao_Atendente_RetornaPercentualPerfilComissao_Produto = rstTmp!PercentualComissao
Else
   Atendimento_ObterComissao_Atendente_RetornaPercentualPerfilComissao_Produto = 0
End If


Exit Function
skdsjdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "Atendimento_ObterComissao_Atendente_RetornaPercentualPerfilComissao_Produto", vbInformation
Atendimento_ObterComissao_Atendente_RetornaPercentualPerfilComissao_Produto = -1
End Function
Function Atendimento_ObterComissao_Atendente_RetornaPercentualPerfilComissao_Servico(nIdServico As Long, nCodigoVendedor As Integer, cNomeModulo As String)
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

Atendimento_ObterComissao_Atendente_RetornaPercentualPerfilComissao_Servico = dDaoDinnamuS.GerarResultSet(cStringSQL)!PercentualComissao

Exit Function
skdsjdjsk:
    MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "Atendimento_ObterComissao_Atendente_RetornaPercentualPerfilComissao_Servico", vbInformation
    Atendimento_ObterComissao_Atendente_RetornaPercentualPerfilComissao_Servico = -1
End Function

Function Atendimento_ObterComissao_Vendedor(nCodigoVendedor As Integer, nLoja As Integer) As Currency
Dim nComissaoVendedor As Currency
Dim cStringSQL As String

cStringSQL = "select case when comissao is null then 0 else comissao end Comissao from vendedor where codigo=" & nCodigoVendedor & " and loja=" & nLoja

nComissaoVendedor = dDaoDinnamuS.GerarResultSet(cStringSQL)!comissao

Atendimento_ObterComissao_Vendedor = nComissaoVendedor

Exit Function
skdsjdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "Atendimento_Excluir_Pagto_Servico", vbInformation
End Function

Function Atendimento_MovimentaEstoque_LoteProduto(nIdProduto As Long, cIdLote As String, nQuantidade As Currency, cTipo As String) As Boolean
On Error GoTo dsdjsj
Dim cStringSQL As String

cStringSQL = "update itensgradeproduto_lotes set qtUnidadeProduto=qtUnidadeProduto " & cTipo & Replace(CStr(nQuantidade), ",", ".") & " where idProduto=" & nIdProduto & " and idLote='" & cIdLote & "'"

Atendimento_MovimentaEstoque_LoteProduto = dDaoDinnamuS.ExecutaSQL(cStringSQL)

Exit Function
dsdjsj:
MsgBox Err.Description
End Function




Function Atendimento_AtualizaPagtoorc(nCodigoVenda As Long, cControleCx_Pagto As String, nObjetoCaixa_Pagto As Integer, nCodCaixa_pagto As Integer) As Boolean
On Error GoTo dkjdjkfdk
        

Dim cStringSQL As String
 
cStringSQL = "update pagtoorc set Condicional_Marcado_Exclusao =0, controlecx='" & cControleCx_Pagto & "',codcaixa=" & nCodCaixa_pagto & ",objetocaixa=" & nObjetoCaixa_Pagto & " where codigo =" & nCodigoVenda
 
If Not dDaoDinnamuS.ExecutaSQL(cStringSQL) Then Exit Function

cStringSQL = "update itensorc set EstoqueOK=1 where codigo=" & nCodigoVenda & " and (EstoqueOK is null or EstoqueOK=0)"
  
If Not dDaoDinnamuS.ExecutaSQL(cStringSQL) Then Exit Function
  
Atendimento_AtualizaPagtoorc = True

Exit Function

dkjdjkfdk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "Atendimento_AtualizaPagtoorc", vbInformation
 


End Function

