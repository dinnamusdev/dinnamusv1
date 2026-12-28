Attribute VB_Name = "Module6"
Private nCodigoUnificacao As Double
Private nTempCodigoUnificacao As Double
Private dDaoUnificacao As DAO_DinnamuS.conexao

Public Function Unificacao_2_CodigoUnificacao()
Unificacao_2_CodigoUnificacao = nCodigoUnificacao
End Function
Public Function Unificacao_2_Gravar(dDaoUnif As DAO_DinnamuS.conexao, dData As Date, nFilial As Integer, _
                             ccCliente As FUNCOES_EXTRAS.cliente, cControleCX As String, nLoja As Integer, _
                             nCodCaixa As Integer, nObjetoCaixa As Integer, clNotas As Collection, _
                             rstPagtoOrc As ADODB.Recordset, _
                             rstParcOrc As ADODB.Recordset, rstCheques As ADODB.Recordset, nDescNota As Currency, _
                             nTotalUnificacao As Currency) As Boolean
On Error GoTo sddsds

Set dDaoUnificacao = dDaoUnif

nTempCodigoUnificacao = 0
nCodigoUnificacao = 0

If dDaoUnificacao.IniciarTransaction() Then

     If Unificacao_2_Gravar_Acao( _
                             dData, nFilial, _
                             ccCliente, cControleCX, nLoja, _
                             nCodCaixa, nObjetoCaixa, clNotas, _
                              rstPagtoOrc, _
                             rstParcOrc, rstCheques, nDescNota, _
                             nTotalUnificacao) Then
                             
        If dDaoUnificacao.GravarTransacao() Then
           Unificacao_2_Gravar = True
           nCodigoUnificacao = nTempCodigoUnificacao
        End If
     Else
        dDaoUnificacao.DefazerTransacao
     End If
End If



Exit Function
sddsds:
MsgBox Err.Description & "-Unificacao_2_Gravar"

End Function

Private Function Unificacao_2_Gravar_Acao(dData As Date, nFilial As Integer, ccCliente As FUNCOES_EXTRAS.cliente, cControleCX As String, nLoja As Integer, nCodCaixa As Integer, nObjetoCaixa As Integer, clNotas As Collection, rstPagtoOrc As ADODB.Recordset, rstParcOrc As ADODB.Recordset, rstCheques As ADODB.Recordset, nDescNota As Currency, nTotalUnificacao As Currency) As Integer
On Error GoTo sddsds
Dim nJuros  As Currency
Dim nIncidencia  As Integer
Dim nTipo As Integer
Dim cSQLData1 As String
Dim cLista  As String

With Form1.lojaAtual.Recordset
      nJuros = IIf(IsNull(!juros), 0, !juros)
      nIncidencia = IIf(IsNull(!Incidencia), 0, !Incidencia)
      nTipo = IIf(IsNull(!TIPO), 0, !TIPO)
End With

If Not Unificacao_2_LimpandoRegistrosAntigos(clNotas) Then Exit Function

nTempCodigoUnificacao = Unificacao_2_RegistrarUnificacao(clNotas(1), dData, nDescNota)

If nTempCodigoUnificacao = 0 Then Exit Function
 



If Not Unificacao_2_RegistrarFormaDePagamento(clNotas, cControleCX, nCodCaixa, nObjetoCaixa, nLoja, rstPagtoOrc, rstParcOrc) Then Exit Function

If Not Unificacao_2_RegistrarFormaDePagamento_Parcelas(clNotas(1), nLoja, rstParcOrc, nJuros, 0, "", "") Then Exit Function

Set cnConexaoUniversal = dDaoUnificacao.GetObjetoConexao

If Not Unificacao_2_GerarFinanceiro(nTempCodigoUnificacao, clNotas(1), nLoja, nJuros, nIncidencia, nTipo, ccCliente, rstCheques) Then Exit Function

For i = 1 To clNotas.Count
    cLista = cLista & clNotas(i) & IIf(i < clNotas.Count, ",", "")
Next
   

   
For i = 1 To clNotas.Count

    Set frmNovaUnificacao.data1.Recordset = dDaoUnificacao.GerarResultSet("select * from itensorc where codigo = " & clNotas(i))
    
    nCodigoVendedor = dDaoUnificacao.GerarResultSet("select codvendedor from dadosorc where codigo =" & clNotas(i)).Fields("codvendedor").Value
    
    If Not Unificacao_2_RegistrarUnificacaoNotasParticipantes(nTempCodigoUnificacao, clNotas(i), CDbl(nCodigoVendedor)) Then Exit Function
    
    Dim rstDadosOrc As New ADODB.Recordset
    
    Set rstDadosOrc = dDaoUnificacao.GerarResultSet("select sum(io.total) total, do.desconto from dadosorc do, itensorc io where io.codigo=do.codigo and do.codigo=" & clNotas(i) & " group by do.desconto")
    
    If rstDadosOrc.RecordCount > 0 Then
        
        If Not Form1.Efetiva_Itens_Orcamento_unificado(, CDbl(nCodigoVendedor), nLoja, , frmNovaUnificacao, rstDadosOrc.Fields("total").Value, rstDadosOrc.Fields("desconto").Value) Then Exit Function
    
    Else
        Exit Function
    End If
    If Not BaixaEstoque("", frmNovaUnificacao.data1.Recordset, clNotas(i), 2, "Saida por Venda", "S", nLoja, , , , nFilial) Then Exit Function
  
    If Not Atendimento_MovimentaEstoque_BaixaEstoqueLote(frmNovaUnificacao.data1.Recordset) Then Exit Function
 
    If Not Atendimento_AtualizaPagtoorc(clNotas(i), cControleCX, nObjetoCaixa, nCodCaixa) Then Exit Function
      
Next

If Not Unificacao_2_AtualizarDadosorc(clNotas, cControleCX, nCodCaixa, nObjetoCaixa, ccCliente, nTempCodigoUnificacao, dData, nFilial, nDescNota, nTotalUnificacao) Then Exit Function

Unificacao_2_Gravar_Acao = True

Exit Function
sddsds:
MsgBox Err.Description & "-Unificacao_2_Gravar_Acao"
 
End Function

Private Function Unificacao_2_RegistrarFormaDePagamento(clNotas As Collection, cControleCX As String, nCodCaixa As Integer, nObjetoCaixa As Integer, nLoja As Integer, rstPagtoOrc As ADODB.Recordset, rstParcOrc As ADODB.Recordset) As Boolean
On Error GoTo sddsds

Dim cSQL As String
Dim nCodigoNotaPrincipal As Double
nCodigoNotaPrincipal = clNotas(1)
With rstPagtoOrc
    If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                    cSQL = "INSERT INTO pagtoorc(idunico, codigo, codforma, forma, data, valor, grupoforma, destino, cartao, avista, loja, OBJETOCAIXA, CODCAIXA, ControleCx) values " & _
                    "(" & GerarNovoCodigoTabela(dDaoUnificacao.GetObjetoConexao, "pagtoorc") & "," & _
                    nCodigoNotaPrincipal & ",'" & rstPagtoOrc.Fields("codforma").Value & _
                    "','" & rstPagtoOrc.Fields("forma").Value & "','" & _
                    Format(date, "mm/dd/yy") & "'," & Replace(rstPagtoOrc.Fields("valor").Value, ",", ".") & _
                    ",'" & rstPagtoOrc.Fields("grupoforma").Value & "','" & rstPagtoOrc.Fields("destino").Value & _
                    "','" & rstPagtoOrc.Fields("cartao").Value & "','" & _
                    rstPagtoOrc.Fields("avista").Value & "'," & nLoja & "," & nObjetoCaixa & "," & _
                    nCodCaixa & ",'" & cControleCX & "')"
                    
                    If Not dDaoUnificacao.ExecutaSQL(cSQL) Then Exit Function
                    
                     .MoveNext
        Wend
    End If
End With

For i = 2 To clNotas.Count
    
                cSQL = "INSERT INTO pagtoorc(idunico, codigo, codforma, forma, data, valor, grupoforma, destino, cartao, avista, loja, OBJETOCAIXA, CODCAIXA, ControleCx) values " & _
                    "(" & GerarNovoCodigoTabela(dDaoUnificacao.GetObjetoConexao, "pagtoorc") & "," & _
                    clNotas(i) & ",'0','','" & _
                    Format(date, "mm/dd/yy") & "',0,'UNIFICACA0','','0',''," & nLoja & "," & nObjetoCaixa & "," & _
                    nCodCaixa & ",'" & cControleCX & "')"
                    
                    If Not dDaoUnificacao.ExecutaSQL(cSQL) Then Exit Function


Next


Unificacao_2_RegistrarFormaDePagamento = True

Exit Function
sddsds:
MsgBox Err.Description & "- Unificacao_2_RegistrarFormaDePagamento"

End Function

Private Function Unificacao_2_RegistrarFormaDePagamento_Parcelas(nCodigoNotaPrincipal As Double, nLoja As Integer, rstParcOrc As ADODB.Recordset, nJuros As Currency, nCartao As Integer, cAvista As String, cControle As String) As Boolean
On Error GoTo sddsds

Dim cSQL As String


With rstParcOrc
    If .RecordCount > 0 Then
        .MoveFirst
        
        While Not .EOF
                    cSQL = "INSERT INTO parcorc(idunico, codigo, data, valor, juros, parcela,  destino, loja,controle) values " & _
                    "(" & GerarNovoCodigoTabela(dDaoUnificacao.GetObjetoConexao, "parcorc") & ", " & _
                    nCodigoNotaPrincipal & ",'" & Format(.Fields("data").Value, "mm/dd/yy") & _
                    "'," & Replace(CStr(.Fields("valor").Value), ",", ".") & "," & Replace(CStr(nJuros), ",", ".") & "," & _
                    .Fields("parcela").Value & ",'" & .Fields("destino").Value & "'," & nLoja & ",'" & .Fields("codforma").Value & "')"
                    
                    If Not dDaoUnificacao.ExecutaSQL(cSQL) Then Exit Function
                    
                     .MoveNext
        Wend
    End If
    
    
End With

Unificacao_2_RegistrarFormaDePagamento_Parcelas = True

Exit Function
sddsds:
MsgBox Err.Description & "- Unificacao_2_RegistrarFormaDePagamento_Parcelas"

End Function

Private Function Unificacao_2_LimpandoRegistrosAntigos(clNota As Collection) As Boolean
On Error GoTo sddsds
Dim nCodigoNotaPrincipal As Double

For i = 1 To clNota.Count

    nCodigoNotaPrincipal = clNota(i)
    
    If dDaoUnificacao.GerarResultSet("select 1 from pagtoorc where codigo=" & nCodigoNotaPrincipal).RecordCount > 0 Then
       If Not dDaoUnificacao.ExecutaSQL("delete pagtoorc where codigo=" & nCodigoNotaPrincipal) Then Exit Function
    End If
    
    If dDaoUnificacao.GerarResultSet("select 1 from parcorc where codigo=" & nCodigoNotaPrincipal).RecordCount > 0 Then
       If Not dDaoUnificacao.ExecutaSQL("delete parcorc where codigo=" & nCodigoNotaPrincipal) Then Exit Function
    End If
    
    If dDaoUnificacao.GerarResultSet("select 1 from dadosunificacao where notaprincipal=" & nCodigoNotaPrincipal).RecordCount > 0 Then
       If Not dDaoUnificacao.ExecutaSQL("delete dadosunificacao where notaprincipal=" & nCodigoNotaPrincipal) Then Exit Function
    End If
    

Next

Unificacao_2_LimpandoRegistrosAntigos = True

Exit Function
sddsds:
MsgBox Err.Description & "- Unificacao_2_LimpandoRegistrosAntigos"

End Function

Private Function Unificacao_2_RegistrarUnificacao(nCodigoPrincipal As Double, dData As Date, nDesconto As Currency) As Double
On Error GoTo sddsds

Dim cSQL As String
Dim nCodigoUnificacao As Double

nCodigoUnificacao = GerarNovoCodigoTabela(dDaoUnificacao.GetObjetoConexao, "dadosunificacao")

cSQL = "insert into dadosunificacao(docgerado,data,feito,notaprincipal,desconto) values " & _
                            "(" & nCodigoUnificacao & ",'" & Format(dData, "mm/dd/yy") & "','S'," & nCodigoPrincipal & "," & Replace(CStr(nDesconto), ",", ".") & ")"
                            
If Not dDaoUnificacao.ExecutaSQL(cSQL) Then Exit Function

Unificacao_2_RegistrarUnificacao = nCodigoUnificacao

Exit Function
sddsds:
MsgBox Err.Description & "- Unificacao_2_RegistrarUnificacao"


End Function

Private Function Unificacao_2_RegistrarUnificacaoNotasParticipantes(nCodigoUnificacaoNotas As Double, nNota As Double, nVendedor As Double) As Boolean
On Error GoTo sddsds

Dim cSQL As String
Dim nIdUnicoNotasUnificadas As Double

nIdUnicoNotasUnificadas = GerarNovoCodigoTabela(dDaoUnificacao.GetObjetoConexao, "notasunificadas")

cSQL = "insert into notasunificadas(idunico, docgerado, nota, vendedor) values " & _
                            "(" & nIdUnicoNotasUnificadas & "," & nCodigoUnificacaoNotas & "," & nNota & "," & nVendedor & ")"
                            
Unificacao_2_RegistrarUnificacaoNotasParticipantes = dDaoUnificacao.ExecutaSQL(cSQL)


Exit Function
sddsds:
MsgBox Err.Description & "- Unificacao_2_RegistrarUnificacaoNotasParticipantes"


End Function



Private Function Unificacao_2_GerarFinanceiro(nCodigoUnificacaoFinanceiro As Double, nCodigoNota As Double, nLoja As Integer, nJuros As Currency, nIncidencia As Integer, nTipo As Integer, cCliente As FUNCOES_EXTRAS.cliente, rstCheque As ADODB.Recordset) As Boolean
On Error GoTo sddsds

Dim rstData5 As New ADODB.Recordset
Set rstData5 = dDaoUnificacao.GerarResultSet("select * from pagtoorc where codigo=" & nCodigoNota)
'With unificacao
     
     If rstData5.RecordCount = 0 Then
        MsgBox "É necessário informar uma forma de pagamento", vbInformation, "Unificacao"
        Unificacao_2_GerarFinanceiro = False
        Exit Function
    End If
    

    rstData5.MoveFirst
    Dim rstParcorcTmp As New ADODB.Recordset
    While Not rstData5.EOF
        
              vResposta = False
              vTentativas = 0
              Set rstParcorcTmp = dDaoUnificacao.GerarResultSet("select * from parcorc where codigo=" & nCodigoNota & " and controle='" & rstData5.Fields("codforma").Value & "'")
              If rstData5!destino = "A Receber & Crediario" Then
                  'DoEvents
                  If Not Unificacao_GerarContasAReceber(nCodigoUnificacaoFinanceiro, nLoja, rstData5.Fields("data").Value, _
                      cCliente.Codigo, cCliente.nome, rstData5.Fields("forma").Value, rstData5.Fields("codforma").Value, _
                      nTipo, nIncidencia, nJuros, _
                      rstParcorcTmp) Then
                      Exit Function
                  End If
              ElseIf rstData5!destino = "Cartao de Credito" Then
                  
                  If Not Unificacao_2_Efetiva_Cartao(nCodigoUnificacaoFinanceiro, nLoja, cCliente, rstData5.Fields("valor").Value, _
                      rstParcorcTmp, rstData5.Fields("cartao").Value, rstData5.Fields("AVISTA").Value, 0) Then
                     Exit Function
                  End If
              ElseIf rstData5!destino = "Cheques Recebidos" Then
                  rstCheque.Filter = ""
                  rstCheque.Filter = "codforma=" & rstData5.Fields("codforma").Value
                  If Not Unificacao_2_Efetiva_Cheque(cCliente, nLoja, nCodigoUnificacaoFinanceiro, rstCheque) Then
                      Exit Function
                  End If
              End If
        
              If Not rstData5.EOF Then
                 rstData5.MoveNext
              End If
     Wend
'End With

Unificacao_2_GerarFinanceiro = True


Exit Function
sddsds:
MsgBox Err.Description & " - Unificacao_2_GerarFinanceiro"
 
End Function


Function Unificacao_GerarContasAReceber(nCodigoUnificacao As Double, nLoja As Integer, dData As Date, nCodigoCliente As Double, cNomeCliente As String, cForma As String, cCodForma As String, vTipo As Integer, vIncidencia As Integer, vJuros As Currency, rstParcOrc As ADODB.Recordset) As Boolean
On Error GoTo sddsds

Dim cDoc As String

cDoc = CStr(nCodigoUnificacao) & "U"

With rstParcOrc
    If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                If Not Atendimento_RegistraContasAReceber(cDoc, rstParcOrc.Fields("parcela").Value, CStr(nCodigoCliente) _
                     , cNomeCliente, cCodForma, cForma, rstParcOrc.Fields("valor").Value, _
                    rstParcOrc.Fields("valor").Value, dData, rstParcOrc.Fields("data").Value, _
                    rstParcOrc.Fields("data").Value, vTipo, vIncidencia, vJuros, "N", nLoja, , dDaoUnificacao.GetObjetoConexao) Then
                    
                    Exit Function 'Sai com Erro
                End If
                .MoveNext
        Wend
    End If
    
    
End With

Unificacao_GerarContasAReceber = True

Exit Function
sddsds:
MsgBox Err.Description & " - Unificacao_GerarContasAReceber"

End Function

Function Unificacao_2_AtualizarDadosorc(clNotas As Collection, cControleCX As String, _
                                        nCodCaixa As Integer, nObjetoCaixa As Integer, _
                                        cCliente As FUNCOES_EXTRAS.cliente, nCodigoUnificacao As Double, _
                                        dData As Date, nFilial As Integer, nDescNota As Currency, _
                                        nTotalUnificacao As Currency) As Boolean
On Error GoTo sdkjskj


Dim rstDadosOrc As New ADODB.Recordset
Dim rstData1 As New ADODB.Recordset
Dim nTotalLiquidoNota As Currency
Dim nPercDesconto  As Currency

nPercDesconto = Round2((CCur(nDescNota) * 100) / nTotalUnificacao, 2)

For i = 1 To clNotas.Count
     Set rstDadosOrc = dDaoUnificacao.Gerar_ResultSet_Editaval("select * from dadosorc where codigo=" & clNotas(i), adOpenDynamic, adLockBatchOptimistic)
     With rstDadosOrc
        '!CODVENDEDOR = .Fields("codvendedor")
        !Feito = "S"
        !recebido = "S"
        !controlecx = cControleCX
        '!valor = nTotalVendaNota
        !Data = dData
        !Filial = nFilial
        !CodCliente = cCliente.Codigo
        !cliente = cCliente.nome
        !CodigoVenda = nCodCaixa
        !CODCAIXA = nCodCaixa
        !ObjetoCaixa = nObjetoCaixa
        
        Set rstData1 = dDaoUnificacao.Gerar_ResultSet_Editaval("select * from itensorc where codigo=" & !Codigo, adOpenDynamic, adLockBatchOptimistic)
        
        nTotalLiquidoNota = 0
        With rstData1
            If .RecordCount > 0 Then
               .MoveFirst
               While Not .EOF
                         !Liquido = !Total - Round2((!Total * (nPercDesconto / 100)), 2)
                         nTotalLiquidoNota = nTotalLiquidoNota + !Total
                         .Update
                         .MoveNext
               Wend
            End If
        End With
        !totalbruto = nTotalLiquidoNota
        .UpdateBatch adAffectAllChapters
    End With
Next


Unificacao_2_AtualizarDadosorc = True

Exit Function
sdkjskj:
 MsgBox Err.Description
 

End Function


Public Function Unificacao_2_Efetiva_Cheque(cCliente As FUNCOES_EXTRAS.cliente, nLoja As Integer, nCodigoUnificacao As Double, rstCheques As ADODB.Recordset) As Boolean
On Error GoTo Erro
Dim nChaveCheque As Double
Dim nChaveId  As Double
Dim cStringSQL As String
Dim tmp_recordset As ADODB.Recordset

rstCheques.MoveFirst
While Not rstCheques.EOF
          nChaveId = GerarNovoCodigoTabela(cnConexaoUniversal.ConnectionString, "cheques")
    
            
          If Not Atendimento_RegistraCheque(Trim(CStr(nCodigoUnificacao)), CStr(nCodigoUnificacao) & "U", rstCheques.Fields("parcela").Value, _
                                             rstCheques.Fields("vencimento").Value, date, rstCheques.Fields("valor").Value, _
                                            rstCheques.Fields("banco").Value, _
                                            rstCheques.Fields("conta").Value, _
                                            rstCheques.Fields("agencia").Value, _
                                            rstCheques.Fields("numero").Value, _
                                            "0", "A DEPOSITAR", _
                                            rstCheques.Fields("vencimento").Value, nLoja, cCliente.Codigo, _
                                            cCliente.CPF, _
                                            cCliente.nome, rstCheques.Fields("titular").Value, _
                                           rstCheques.Fields("cpftitular").Value, nChaveId, rstCheques.Fields("codtitular").Value) Then
                                                          
             Exit Function
        End If
        
        
        nChaveCheque = nChaveId
        
        If Not Atendimento_RegistraOcorrenciaInicialCheque(CDbl(nChaveCheque), "0", "A Depositar", rstCheques.Fields("vencimento").Value, rstCheques.Fields("valor").Value) Then
           Exit Function
        End If
        
        rstCheques.MoveNext
Wend


Unificacao_2_Efetiva_Cheque = True

Exit Function
Erro:
MsgBox Err.Description & " - Unificacao_2_Efetiva_Cheque"
 
 
End Function


Public Function Unificacao_2_Efetiva_Cartao(nCodigoUnificacao As Double, nLoja As Integer, cCliente As FUNCOES_EXTRAS.cliente, nTotalParcelas As Currency, rstParcOrc As ADODB.Recordset, nCartao As Integer, cAvista As String, nPerc As Currency) As Boolean
On Error GoTo Erro
Dim tmp_recordset As ADODB.Recordset
Dim nCodigoVenda As Double
Dim interv As Integer
Dim nParcela As Integer
Dim dDiaVencimento As Date
Dim nParcelaNominal As Currency
Dim rstCartao As New ADODB.Recordset
Dim rstFeriado As New ADODB.Recordset
        
Set rstCartao = dDaoUnificacao.GerarResultSet("select * from cartoes where codigocartao=" & nCartao)
                
nCodigoVenda = GerarNovoCodigoTabela(dDaoUnificacao.GetObjetoConexao, "vendascartao")

nPerc = IIf(IsNull(rstCartao!PercAvista), 0, rstCartao!PercAvista)

If Not Atendimento_RegistraCartaoDeCredito(nCodigoVenda, nCodigoUnificacao & "U", date, rstCartao!nome, _
                            rstCartao!codigocartao, Replace(CStr(nTotalParcelas), ",", "."), _
                            Replace(CStr(nTotalParcelas), ",", "."), _
                            IIf(cAvista = "S", 1, 0), 30, nPerc, _
                            cCliente.nome, _
                            nLoja, cCliente.Codigo) Then
    Exit Function
End If
    
While Not rstParcOrc.EOF
          
        dDiaVencimento = rstParcOrc.Fields("data").Value
        nParcelaNominal = rstParcOrc.Fields("valor").Value
        DiaUtil = "N"
        ESabado = "N"
        EDomingo = "N"
        EFeriado = "N"
        While DiaUtil = "N"
            Set rstFeriado = dDaoUnificacao.GerarResultSet("select * from feriado where diaferiado=" & Format(dDiaVencimento, "mm/dd/yy"))
            
            If rstFeriado.RecordCount > 0 Then
                rstFeriado.MoveFirst
            End If
            If rstFeriado.RecordCount > 0 Then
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
        nParcela = nParcela + 1
        
        If Not Atendimento_ParcelaCartaoDeCredito(nCodigoVenda, nParcela, dDiaVencimento, nParcelaNominal, _
                                            Round2(nParcelaNominal - nParcelaNominal * Val(nPerc) / 100, 2)) Then
           Exit Function
        End If
         
        
       
    rstParcOrc.MoveNext
Wend

Unificacao_2_Efetiva_Cartao = True

Exit Function
Erro:
 
MsgBox Err.Description & "- Unificacao_2_Efetiva_Cartao"
 
End Function

Function Unificacao_2_Extornar(dDaoCnx As DAO_DinnamuS.conexao, nCodigoUnificacaoExtornar As Double, bReaproveitarItens As Boolean, cMotivo As String, nLoja As Integer, nFilial As Integer) As Boolean
On Error GoTo ashdasjdak
Set dDaoUnificacao = dDaoCnx
If dDaoUnificacao.IniciarTransaction Then

    Set cnConexaoUniversal = dDaoUnificacao.GetObjetoConexao
    If Unificacao_2_Extornar_Acao(nCodigoUnificacaoExtornar, bReaproveitarItens, cMotivo, nLoja, nFilial) Then
       dDaoUnificacao.GravarTransacao
       Unificacao_2_Extornar = True
    Else
       dDaoUnificacao.DefazerTransacao
    End If
End If

Exit Function
ashdasjdak:
MsgBox Err.Description
End Function

Private Function Unificacao_2_Extornar_Acao(nCodigoUnificacaoExtornar As Double, bReaproveitarItens As Boolean, cMotivo As String, nLoja As Integer, nFilial As Integer) As Boolean
On Error GoTo ashdasjdak
Dim rstNotasUnificadas As New ADODB.Recordset

nRet = Auditar("VENDA", "EXTORNOU UNIFICACAO Nº " & nCodigoUnificacaoExtornar)

Set rstNotasUnificadas = dDaoUnificacao.GerarResultSet("select nota from notasunificadas where docgerado=" & nCodigoUnificacaoExtornar)

With rstNotasUnificadas
     If .AbsolutePosition > 0 Then
        .MoveFirst
        Dim rstData1 As New ADODB.Recordset
        Dim rstDadosOrc As New ADODB.Recordset
        Dim rstItensDev As New ADODB.Recordset
        
        Set cnConexaoUniversal = dDaoUnificacao.GetObjetoConexao
        
        While Not .EOF
                  Set rstData1.DataSource = dDaoUnificacao.GerarResultSet("select * from itensorc where codigo=" & .Fields("nota").Value)
                  
                  If Not Atendimento_Estorno(.Fields("nota").Value, nLoja, rstData1, rstItensDev, nFilial, bReaproveitarItens, cMotivo, , , , , CStr(nCodigoUnificacaoExtornar) & "U") Then Exit Function
                                   
                 dDaoUnificacao.ExecutaSQL "delete from pagtoorc where codigo=" & .Fields("nota").Value
                 
                   dDaoUnificacao.ExecutaSQL "delete from parcorc where codigo=" & .Fields("nota").Value
                                   
                  Set rstDadosOrc = dDaoUnificacao.GerarResultSet("select * from dadosorc where codigo=" & .Fields("nota").Value)
                                   
                   nRet = Auditar("VENDA", "EXTORNOU VENDA Nº " & .Fields("nota").Value & " no valor de " & rstDadosOrc.Fields("valor").Value & " -DATA " & rstDadosOrc.Fields("data").Value)
                   
                   
                  .MoveNext
        Wend
        
        If Not dDaoUnificacao.ExecutaSQL("delete from dadosunificacao where docgerado=" & nCodigoUnificacaoExtornar) Then Exit Function
        
        If Not dDaoUnificacao.ExecutaSQL("delete from notasunificadas where docgerado=" & nCodigoUnificacaoExtornar) Then Exit Function
                
     End If
End With

Unificacao_2_Extornar_Acao = True

Exit Function
ashdasjdak:
MsgBox Err.Description
End Function
