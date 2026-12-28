Attribute VB_Name = "Module2"
Private Function Venda_CarregarDadosVenda(nCodigoVenda As Long) As ADODB.Recordset
On Error GoTo sdkjsjk

Set Venda_CarregarDadosVenda = dDaoDinnamuS.GerarResultSet("SELECT * FROM DADOSORC WHERE CODIGO=" & nCodigoVenda)

Exit Function
sdkjsjk:
MsgBox Err.Description

End Function

Private Function Venda_CarregarDadosCartao(nCodigoCartao As Long) As ADODB.Recordset
On Error GoTo sdkjsjk

Set Venda_CarregarDadosCartao = dDaoDinnamuS.GerarResultSet("SELECT * FROM CARTOES WHERE CodigoCartao=" & nCodigoCartao)

Exit Function
sdkjsjk:
MsgBox Err.Description

End Function

Private Function Venda_CarregarFormasDePagamento(nCodigoVenda As Long) As ADODB.Recordset
On Error GoTo sdkjsjk

Set Venda_CarregarFormasDePagamento = dDaoDinnamuS.GerarResultSet("SELECT * FROM PAGTOORC WHERE CODIGO=" & nCodigoVenda)

Exit Function
sdkjsjk:
MsgBox Err.Description

End Function


Private Function Venda_CarregarItensDevolvidos(nCodigoVenda As Long) As ADODB.Recordset
On Error GoTo sdkjsjk

Set Venda_CarregarItensDevolvidos = dDaoDinnamuS.GerarResultSet("SELECT * FROM itensdevolvidos WHERE CODIGO=" & nCodigoVenda)

Exit Function
sdkjsjk:
MsgBox Err.Description
End Function

Private Function Venda_CarregarItensVendidos(nCodigoVenda As Long) As ADODB.Recordset
On Error GoTo sdkjsjk

Set Venda_CarregarItensVendidos = dDaoDinnamuS.GerarResultSet("SELECT * FROM itensorc WHERE CODIGO=" & nCodigoVenda)

Exit Function
sdkjsjk:
MsgBox Err.Description

End Function


Private Function Venda_CarregarDadosParcelas(nCodigoVenda As Long, cControle As String) As ADODB.Recordset
On Error GoTo sdkjsjk

Set Venda_CarregarDadosParcelas = dDaoDinnamuS.GerarResultSet("SELECT * FROM parcorc WHERE CODIGO=" & nCodigoVenda & " and controle='" & cControle & "'")

Exit Function
sdkjsjk:
MsgBox Err.Description

End Function
Private Function Venda_CarregarDadosLoja(nCodigoLoja As Integer) As ADODB.Recordset
On Error GoTo sdkjsjk

Set Venda_CarregarDadosLoja = dDaoDinnamuS.GerarResultSet("SELECT * FROM Lojas WHERE CODIGO=" & nCodigoLoja)

Exit Function
sdkjsjk:
MsgBox Err.Description

End Function

Public Function Venda_Efetiva_Troca_Rapida(nCodigoVenda As Long) As Boolean
On Error GoTo Erro

Dim cStringSQL As String

cStringSQL = "insert into pagtoorc (Codigo,CodForma,GrupoForma,Forma,dataFat,Valor,Dias) values " & _
"(" & nCodigoVenda & ",'','Troca','','" & Format(Date, "mm/dd/yy") & "',0,0)"

If Not dDaoDinnamuS.ExecutaSQL(cStringSQL) Then Exit Function


cStringSQL = "update dadosorc set Valor=0,totalbruto=0 where codigo=" & nCodigoVenda

If Not dDaoDinnamuS.ExecutaSQL(cStringSQL) Then Exit Function


Efetiva_Troca_Rapida = True


Exit Function
Erro:
MsgBox Err.Description, vbExclamation, "Automação DinnamuS"

End Function

Public Function Efetiva_Crediario(nCodigoVenda As Long, cControle As String, nCodigoCliente As Long, cNomeCliente As String, nCodigoLoja As Integer, rstDadosFormaPagamento As ADODB.Recordset, vIncidencia As Double, vJuros As Double, vTipo As String, cControleCX As String, Optional bOS As Boolean, Optional nIdRecebimento As Long, Optional bUnificacao As Boolean, Optional cDocGeradoUnificacao As String) As Boolean
On Error GoTo Erro
Dim cDoc As String

Set rstParcelasFormaDePagamento = Venda_CarregarDadosParcelas(nCodigoVenda, cControle)

With rstParcelasFormaDePagamento
    .MoveFirst
    While Not .EOF
          If Not bUnificacao Then
             cDoc = Trim(CStr(nCodigoVenda)) & IIf(bOS, "-" & Trim(CStr(nIdRecebimento)), "")
          Else
             cDoc = cDocGeradoUnificacao & "U"
          End If
          If Not Atendimento_RegistraContasAReceber(CStr(cDoc), !parcela, CStr(nCodigoCliente), cNomeCliente, rstDadosFormaPagamento!CodForma, rstDadosFormaPagamento!Forma, !valor, !valor, Date, !Data, !Data, CInt(vTipo), CInt(vIncidencia), CCur(vJuros), "N", nCodigoLoja) Then
             Exit Function
          End If
         .MoveNext
     Wend
End With

Efetiva_Crediario = True

Exit Function
Erro:
MsgBox "Erro ao efetivar as parcelas do cridiário." & Err.Description, vbCritical, "Automação DinnamuS"
 
End Function

Public Function Efetiva_Cartao(nCodigoLoja As Integer, nCodigoVenda As Long, cControleCX As String, cControleForma As String, nCartao As Integer, cUsarTaxaAvista As String, nValorForma As Currency, Optional bOS As Boolean, Optional nIdRecebimento As Long, Optional bUnificacao As Boolean) As Boolean
On Error GoTo Erro

Dim nTotalParcelas As Integer
Dim nPerc As Currency
Dim nParcela As Integer
Dim dDiaVencimento As Date

Dim nParcelaNominal As Currency

Set rstDadosCartao = Venda_CarregarDadosCartao(CDbl(nCartao))
 
If rstDadosCartao.RecordCount = 0 Then
   MsgBox "Erro no cadastro na forma de pagamento. Não foi definida a operadora de cartão de crédito.", vbExclamation, "DinnamuS"
   Exit Function
End If
    
If cUsarTaxaAvista = "S" Then
   nPerc = rstDadosCartao!PercAvista
Else
   nPerc = rstDadosCartao!PercAprazo
End If

nTotalParcelas = 0

Set rstParcelasFormaDePagamento = Venda_CarregarDadosParcelas(nCodigoVenda, cControleForma)

nTotalParcelas = rstParcelasFormaDePagamento.RecordCount

        
If Not Atendimento_RegistraCartaoDeCredito(nCodigoVenda, Trim(CStr(nCodigoVenda)) & IIf(bUnificacao, "U", ""), Date, rstDadosCartao!nome, rstDadosCartao!CodigoCartao, Replace(CStr(nTotalParcelas), ",", "."), Replace(CStr(nValorForma), ",", "."), IIf(cUsarTaxaAvista = "S", 1, 0), IIf(IsNull(rstDadosCartao!intervalo), 0, rstDadosCartao!intervalo), nPerc, "", nCodigoLoja) Then
    Exit Function
End If
 
nParcela = 1

dDataBase = Date

rstParcelasFormaDePagamento.MoveFirst
         
While Not rstParcelasFormaDePagamento.EOF

        dDiaVencimento = rstParcelasFormaDePagamento!Data
        nParcelaNominal = rstParcelasFormaDePagamento!valor
        If Not Atendimento_ParcelaCartaoDeCredito(nCodigoVenda, nParcela, dDiaVencimento, nParcelaNominal, _
                                            Round(nParcelaNominal - (nParcelaNominal * Val(nPerc)) / 100, 2)) Then
           Exit Function
        End If
        
        nParcela = nParcela + 1
    
        rstParcelasFormaDePagamento.MoveNext
Wend
                
Efetiva_Cartao = True

Exit Function
Erro:
 
MsgBox "Não foi possivel efetivar as parcelas do cartão - " & Err.Description, vbCritical, "Automação DinnamuS"
Efetiva_Cartao = False

End Function





Public Function Efetiva_Cheque(cCodCliente As String, cNomeCliente As String, nCodigoLoja As Integer, nCodigoVenda As Long, cControleForma As String, cControleCX As String, Optional bOS As Boolean, Optional nIdRecebimento As Long, Optional bUnificacao As Boolean) As Boolean
On Error GoTo Erro
Dim nChaveCheque As Integer
Dim cStringSQL As String
Dim tmp_recordset As ADODB.Recordset
Dim rstChequesOrc As ADODB.Recordset
Dim rstParcelas As ADODB.Recordset
cStringSQL = IIf(bOS, "orc='" & nCodigoVenda & "-" & cControleForma & "'", "orc='" & nCodigoVenda & IIf(bUnificacao, "U", "") & "-" & cControleForma & "'")

Set rstChequesOrc = dDaoDinnamuS.GerarResultSet("select * from chequesorcamento where " & cStringSQL)

Set rstParcelas = Venda_CarregarDadosParcelas(nCodigoVenda, cControleForma)

With rstParcelas
    .MoveFirst
    While Not .EOF
          
    
          If Not Atendimento_RegistraCheque(Trim(CStr(!codigo)) & IIf(bOS, "-" & Trim(CStr(nIdRecebimento)), ""), CStr(rstChequesOrc!chaveid), _
                                            IIf(IsNull(rstChequesOrc!parcela), "", rstChequesOrc!parcela), _
                                            !Data, Date, !valor, _
                                            IIf(IsNull(rstChequesOrc!Banco), "", rstChequesOrc!Banco), _
                                            IIf(IsNull(rstChequesOrc!conta), "", rstChequesOrc!conta), _
                                            IIf(IsNull(rstChequesOrc!agencia1), "", rstChequesOrc!agencia1), _
                                            IIf(IsNull(rstChequesOrc!numerocheque), "", rstChequesOrc!numerocheque), _
                                            "0", "A DEPOSITAR", _
                                            !Data, nCodigoLoja, cCodCliente, _
                                            IIf(IsNull(rstChequesOrc!CPFCLIENTE), "", rstChequesOrc!CPFCLIENTE), _
                                            cNomeCliente, IIf(IsNull(rstChequesOrc!titular), "", rstChequesOrc!titular), _
                                           IIf(IsNull(rstChequesOrc!cpftitular), "", rstChequesOrc!cpftitular)) Then Exit Function
                                           
                                           Set tmp_recordset = dDaoDinnamuS.GerarResultSet("select chaveid from cheques where numero='" & Trim(CStr(!codigo)) & IIf(bOS, "-" & Trim(CStr(nIdRecebimento)), "") & "' and orc='" & CStr(rstChequesOrc!chaveid) & "'")
                                           
            If tmp_recordset.RecordCount > 0 Then
               nChaveCheque = tmp_recordset!chaveid
            Else
               Exit Function
            End If
            
            If Not Atendimento_RegistraOcorrenciaInicialCheque(CDbl(nChaveCheque), "0", "A Depositar", !Data, IIf(IsNull(rstChequesOrc!valor), 0, rstChequesOrc!valor)) Then
               Exit Function
            End If
            rstChequesOrc.MoveNext
        
            .MoveNext
    Wend
End With

Efetiva_Cheque = True

Exit Function
Erro:
MsgBox "Não foi possível efetivar as parcelas do(s) cheque(s)." & vbCrLf & vbCrLf & Err.Description, vbCritical, "Automação DinnamuS"
 
 
End Function

Public Function Efetiva_Itens_Orcamento(nCodigoVenda As Long, Optional bVendaCondicional As Boolean, Optional nCodigoVendedor As Integer, Optional nLoja As Integer, Optional dDataComissao As Date, Optional cTipoDocumento As String) As Boolean
On Error GoTo Erro

Dim nLiquido As Currency, nCusto As Currency, nValorDesconto      As Currency, nPercDesconto As Currency

Set rstDadosVenda = Venda_CarregarDadosVenda(nCodigoVenda)
With rstDadosVenda
    nValorDesconto = 0
    nPercDesconto = 0
    If Not IsNull(!Desconto) Then
       If IsNumeric(!Desconto) Then
          nValorDesconto = CCur(IIf(IsNull(!Desconto) Or Len(Trim(!Desconto)) <= 0, 0, !Desconto))
          nPercDesconto = CCur(IIf(IsNull(!percdesc) Or Len(Trim(!percdesc)) <= 0, 0, !percdesc))
       Else
          nValorDesconto = 0
          nPercDesconto = 0
       End If
    End If

End With


Set rstItensDevolvidos = Venda_CarregarItensDevolvidos(nCodigoVenda)

Set rstItensVendidos = Venda_CarregarItensVendidos(nCodigoVenda)

With rstItensVendidos
    If .RecordCount > 0 Then
       .MoveFirst
       While Not .EOF
            If rstItensDevolvidos.RecordCount > 0 Then
                nLiquido = Round(rstDadosVenda!totalbruto / Val(rstItensVendidos.RecordCount), 2)
                nCusto = rstItensVendidos!CUSTO * rstItensVendidos!quantidade
            Else
                If nPercDesconto = 0 Then
                   nLiquido = IIf(IsNull(rstItensVendidos!Total), 0, rstItensVendidos!Total)
                Else
                   nLiquido = rstItensVendidos!Total - (rstItensVendidos!Total * nPercDesconto) / 100
                End If
                nCusto = rstItensVendidos!CUSTO * rstItensVendidos!quantidade
            End If
            If Not Atendimento_AtualizaLiquido_Custo_Itensorc(rstItensVendidos!idunico, nLiquido, nCusto, nCodigoVenda, , nCodigoVendedor, nLoja, bVendaCondicional, rstItensVendidos!codprod, UCase(cTipoDocumento), dDataComissao) Then
                Exit Function
            End If
                                                 
            rstItensVendidos.MoveNext
        Wend
    End If
End With

Efetiva_Itens_Orcamento = True
    
 
Exit Function
Erro:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "Efetiva_Itens_Orcamento", vbInformation
 
End Function


Function Atendimento_AtualizaLiquido_Custo_Itensorc(nIdItensorc As Long, nLiquido As Currency, nCusto As Currency, nCodigoVenda As Long, Optional nCodigoOp As Integer, Optional nCodigoVendedor As Integer, Optional nLoja As Integer, Optional bVendaCondicional As Boolean, Optional nIdItensGrade As Long, Optional cNomeModulo As String, Optional dDataComissao As Date) As Boolean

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

Set rst_SomatariaFormas = dDaoDinnamuS.GerarResultSet(cStringSQL)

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
nPercentualComissao = Atendimento_ObterComissao_Atendente(nCodigoVendedor, nLoja, nIdItensGrade, cNomeModulo, IIf(nCodigoOp = 2, 1, 0))

If nPercentualComissao < 0 Then Exit Function

cStringSQL = "update " & cNomeTabelaItens & " set liquido=" & Replace(nLiquido, ",", ".") & ",custo=" & Replace(nCusto, ",", ".") & ",custo_av=" & Replace(nCustoAV, ",", ".") & ",custo_ap=" & Replace(nCustoAP, ",", ".") & ",lucro_ap=" & Replace(nLucroAP, ",", ".") & ",lucro_av=" & Replace(nLucroAV, ",", ".") & _
IIf(Not bVendaCondicional, ", DataComissao='" & Format(dDataComissao, "mm/dd/yy") & "', ComissaoVendedor=" & Replace(CStr(Round((nLiquido * (nPercentualComissao / 100)), 2)), ",", "."), "") & _
" where idunico=" & nIdItensorc

Atendimento_AtualizaLiquido_Custo_Itensorc = dDaoDinnamuS.ExecutaSQL(cStringSQL)

Exit Function
kskdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "Atendimento_AtualizaLiquido_Custo_Itensorc", vbInformation
 
End Function

Function Atendimento_ObterComissao_Atendente(nCodigoVendedor As Integer, nLoja As Integer, nIdGradeProduto As Long, cNomeModulo As String, nTipoItem As Integer) As Currency
On Error GoTo skdsjdjsk
Dim nComissaoVendedor As Currency
Dim nComissaoDiferenciadaProduto As Currency
Dim cStringSQL As String

'nTipoItem  =0 Produto
'nTipoItem  =1 Servico

Atendimento_ObterComissao_Atendente = -1

If nTipoItem = 0 Then
   nComissaoDiferenciadaProduto = dDaoDinnamuS.GerarResultSet("select case when cp.comissaoadicional is null or cp.comissaoadicional=0 then 0 else cp.ComissaoAdicional end ComissaoAdicional from cadproduto cp inner join Itensgradeproduto Ig on cp.Chaveunica=ig.Codigo where ig.Chaveunica=" & nIdGradeProduto)!ComissaoAdicional
   If nComissaoDiferenciadaProduto > 0 Then
      Atendimento_ObterComissao_Atendente = nComissaoDiferenciadaProduto
      Exit Function
   End If
End If

If dDaoDinnamuS.GerarResultSet("select count(*) TotalPerfilVendedor from Vendedor_ComissaoPerfilModulo V_CPM Inner join Vendedor_ModuloVenda V_MV ON V_MV.CodModulo=V_CPM.CodModulo Inner Join Vendedor V on V.Chaveunica=V_CPM.CodVendedor where V.Codigo=" & nCodigoVendedor & " and V_MV.NomeModulo='" & cNomeModulo & "'")!TotalPerfilVendedor > 0 Then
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
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "Atendimento_Excluir_Pagto_Servico", vbInformation
 
End Function



Public Function GerarSequencialTabela(cnxConexao As ADODB.Connection, cNomeTabela As String, Optional dData As Date) As Collection
On Error GoTo skdjskj

Dim nProximoValor As Long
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
Resume Next
End Function

Public Function Atendimento_TransformaCotacaoEmVenda(nCodigoCotacao As Double, nValorCotacao As Currency, cControleCX As String, _
                                             nCodCaixa As Integer, nObjetoCaixa As Integer, nCodigoVendedor As Integer, _
                                             cNomeVendedor As String, nCodigoCliente As String, cNomeCliente As String, _
                                             cDesconto As String, cPercDesconto As String, cTotalBruto As String, Optional nFilial As Integer, Optional bVendaCondicional As Boolean, Optional cCupomFiscal As String, Optional nSequencialCotacao As Long, Optional nIndiceSequenciamento As Long, Optional bVendaUnificada As Boolean) As Boolean
On Error GoTo dkjdjkfdk
 
Dim cStringSQL As String
 
cStringSQL = "update dadosorc set " & IIf(nSequencialCotacao > 0, " codigocotacao= " & nSequencialCotacao & ",", "") & IIf(nIndiceSequenciamento > 0, " codigoorcamento= " & nIndiceSequenciamento & ",", "") & " recebido='S', feito='" & IIf(bVendaUnificada, "U", "S") & "',  " & _
                            "controlecx='" & cControleCX & "', codcaixa=" & nCodCaixa & ",objetocaixa=" & nObjetoCaixa & ", valor=" & Replace(nValorCotacao, ",", ".") & _
                            ",codcliente='" & nCodigoCliente & "',cliente='" & Left(cNomeCliente, 100) & "',desconto=" & Replace(IIf(Len(Trim(cDesconto)) = 0, "0", cDesconto), ",", ".") & ",percdesc=" & Replace(IIf(Len(Trim(cPercDesconto)) = 0, "0", cPercDesconto), ",", ".") & _
                            ",codvendedor ='" & nCodigoVendedor & "',vendedor='" & cNomeVendedor & "',totalbruto=" & Replace(cTotalBruto, ",", ".") & ",filial=" & nFilial & ",VendaCondicional=" & IIf(bVendaCondicional, 1, 0) & ",COO='" & cCupomFiscal & "'  where codigo =" & nCodigoCotacao
 
 
 

 
Atendimento_TransformaCotacaoEmVenda = dDaoDinnamuS.ExecutaSQL(cStringSQL)

Exit Function

dkjdjkfdk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & String(4, vbCrLf) & Err.Description & String(2, vbCrLf) & cStringSQL & String(4, vbCrLf) & "Atendimento_TransformaCotacaoEmVenda", vbInformation
 


End Function



Public Function Fecha_Venda_Orcamento(nCodigoVenda As Long, cControleCX As String) As Boolean
On Error GoTo Erro

Set rstFormaPagamentoVenda = Venda_CarregarFormasDePagamento(nCodigoVenda)

With rstFormaPagamentoVenda
     If .RecordCount > 0 Then
        .MoveFirst
     Else
        Exit Function
     End If
     
     Dim nValorVenda As Currency, nCodigoLoja As Integer, nCodigoCliente As Long, cNomeCliente As String
     
     Set rstDadosVenda = Venda_CarregarDadosVenda(nCodigoVenda)
        
     With rstDadosVenda
          nValorVenda = IIf(IsNull(!totalbruto), 0, !totalbruto)
          nCodigoLoja = !Loja
          nCodigoCliente = IIf(IsNull(!codcliente), 0, !codcliente)
          cNomeCliente = IIf(IsNull(!cliente), 0, !cliente)
     End With
     
     Set rstItensDevolvidos = Venda_CarregarItensDevolvidos(nCodigoVenda)
     
     If .RecordCount = 0 And rstItensDevolvidos.RecordCount = 0 Then
        MsgBox "É necessário informar uma forma de pagamento", vbInformation, "Venda"
        Fecha_Venda_Orcamento = False
        Exit Function
     End If

    If rstItensDevolvidos.RecordCount > 0 And nValorVenda <= 0 Then
        'Se a venda for uma troca com o valor total <=0
        If Not Venda_Efetiva_Troca_Rapida(nCodigoVenda) Then
            Exit Function
        End If
    Else
        Set rstLoja = Venda_CarregarDadosLoja(nCodigoLoja)
        Dim nJuros  As Currency
        Dim nIncidencia As Integer
        Dim nTipo As Integer
        
        With rstLoja
            nJuros = IIf(IsNull(!juros), 0, !juros)
            nIncidencia = IIf(IsNull(!Incidencia), 0, !Incidencia)
            nTipo = IIf(IsNull(!TIPO), 0, !TIPO)
        End With
    
        .MoveFirst
        
        While Not .EOF
            If IsNull(!controlecx) Then
                vResposta = False
                vTentativas = 0
                If !Destino = "A Receber & Crediario" Then
                    DoEvents
                    If Not Efetiva_Crediario(nCodigoVenda, !Controle, nCodigoCliente, cNomeCliente, nCodigoLoja, rstFormaPagamentoVenda, CDbl(nIncidencia), CDbl(nJuros), CStr(nTipo), cControleCX) Then
                        Exit Function
                    End If
                ElseIf !Destino = "Cartao de Credito" Then
                    DoEvents
                    If Not Efetiva_Cartao(nCodigoLoja, nCodigoVenda, cControleCX, !Controle, !CARTAO, IIf(IsNull(!AVISTA), "N", "S"), !valor) Then
                        Exit Function
                    End If
                ElseIf !Destino = "Cheques Recebidos" Then
                    DoEvents
                    If Not Efetiva_Cheque(CStr(nCodigoCliente), cNomeCliente, nCodigoLoja, nCodigoVenda, !Controle, cControleCX) Then
                        Exit Function
                    End If
                    
                End If
          End If
          If Not .EOF Then
            .MoveNext
          End If
         Wend
 
    End If
    
End With

Fecha_Venda_Orcamento = True

Exit Function
Erro:
MsgBox "Erro ao efetivar formas de pagamento.", vbCritical, "Automação DinnamuS"
Fecha_Venda_Orcamento = False

End Function

Public Function GerarSequencia(rst_DadosVenda As ADODB.Recordset) As Collection
On Error GoTo skdjskj

Dim clRetorno As New Collection
Dim clRetornoGerarSequencia As New Collection
Dim nValorSequencia As Long
Dim nIndiceSeq As Long

If IsNull(rst_DadosVenda!codigocotacao) Then
   Set clRetorno = GerarSequencialTabela(dDaoDinnamuS.GetObjetoConexao, "dadosorc", IIf(IsNull(rst_DadosVenda!Data), Date, rst_DadosVenda!Data))
   If clRetorno("Valor") <= 0 Then Exit Function
   nValorSequencia = clRetorno("Valor")
   nIndiceSeq = clRetorno("IndiceSequenciamento")
Else
   nValorSequencia = rst_DadosVenda!codigocotacao
   nIndiceSeq = rst_DadosVenda!CodigoOrcamento
End If
With clRetornoGerarSequencia
     .Add nValorSequencia, "Valor"
     .Add nIndiceSeq, "IndiceSequenciamento"
End With

Set GerarSequencia = clRetornoGerarSequencia

Exit Function
skdjskj:
MsgBox Err.Description
End Function
