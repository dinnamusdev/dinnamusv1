Attribute VB_Name = "pedido_registra_compra"
Function PedidoRegistra_ListaDeParcelas_SemGeradorParcelas_SQL(fpFormaPag As FormaDePagamento_Pedido) As ClParcela
On Error GoTo kdjkfjdk

Dim clParcelas As New ClParcela
 
Dim dDataPrimeiroVencimento As Date
Dim nIntervaloParcelas As Integer
Dim dDataVencimento As Date
Dim nValorParcela As Currency
Dim nValorDiferenca As Currency

dDataVencimento = fpFormaPag.VencimentoInicial
nIntervaloParcelas = cnConexaoUniversal.Execute("Select intervalo from tiposdepagamentos where codigo=" & fpFormaPag.CodForma & " and loja=" & fpFormaPag.loja)!intervalo
  
nValorParcela = Round(fpFormaPag.valor / fpFormaPag.NumeroDeParcelas, 2)
 
nValorDiferenca = Round(fpFormaPag.valor - (nValorParcela * fpFormaPag.NumeroDeParcelas), 2)
nNumeroParcelas = fpFormaPag.NumeroDeParcelas
While nNumeroParcelas > 0
          If nNumeroParcelas <> fpFormaPag.NumeroDeParcelas Then
             dDataVencimento = DateAdd("d", fpFormaPag.IntervaloEntreParcela, dDataVencimento)
          End If
          If nValorDiferenca <> 0 And nNumeroParcelas = 1 Then
             nValorParcela = nValorParcela + nValorDiferenca
          End If
          clParcelas.Add dDataVencimento, nValorParcela
          nNumeroParcelas = nNumeroParcelas - 1
Wend

Set PedidoRegistra_ListaDeParcelas_SemGeradorParcelas_SQL = clParcelas

Exit Function
kdjkfjdk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & cStringSQL & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "PedidoRegistra_ListaDeParcelas_SemGeradorParcelas_SQL", vbInformation

End Function


Function PedidoRegistra_ListaDeParcelas_ComGeradorParcelas_SQL(fpFormaPag As FormaDePagamento_Pedido) As ClParcela
On Error GoTo kdjkfjdk

Dim clParcelas As New ClParcela
Dim RST_TMP As New ADODB.Recordset
Dim nDias As Integer
Dim nPerc As Currency
Dim dDataVencimento As Date
Dim nValorParcela As Currency

Set RST_TMP = cnConexaoUniversal.Execute("Select percentual,dias from TabparcPagto where codigo in (select distinct chaveunica from TiposDePagamentos where codigo=" & fpFormaPag.CodForma & " and loja=" & fpFormaPag.loja & ")")
With RST_TMP
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                  nDias = IIf(IsNull(!Dias), 0, !Dias)
                  nPerc = IIf(IsNull(!percentual), 0, !percentual)
                  dDataVencimento = DateAdd("d", Val(nDias), fpFormaPag.DataFat)
                  nValorParcela = fpFormaPag.valor * Val(nPerc) / 100
                  clParcelas.Add dDataVencimento, nValorParcela
                  .MoveNext
        Wend
     End If
End With
Set PedidoRegistra_ListaDeParcelas_ComGeradorParcelas_SQL = clParcelas

Exit Function
kdjkfjdk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & cStringSQL & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "PedidoRegistra_ListaDeParcelas_ComGeradorParcelas_SQL", vbInformation

End Function
Function PedidoRegistrar_GerarParcelasFormaPagamento_SQL(fpFormaPag As FormaDePagamento_Pedido) As Boolean
On Error GoTo kdjkfjdk

Dim cStringSQL As String
Dim cUtilizaGerenciadorDeParcelas As String
Dim clParcelasGeradas As New ClParcela
Dim nDias As Integer
Dim nPerc As Currency
Dim dDataVencimento As Date
Dim nValorParcela As Currency


cUtilizaGerenciadorDeParcelas = cnConexaoUniversal.Execute("Select UtilizaCheque from TiposDePagamentos where codigo=" & fpFormaPag.CodForma & " and loja = " & fpFormaPag.loja)!utilizacheque
'If cUtilizaGerenciadorDeParcelas = "S" Then
'   Set clParcelasGeradas = PedidoRegistra_ListaDeParcelas_ComGeradorParcelas_SQL(fpFormaPag)
'Else
Set clParcelasGeradas = PedidoRegistra_ListaDeParcelas_SemGeradorParcelas_SQL(fpFormaPag)
'End If
If clParcelasGeradas.Count = 0 Then Exit Function
Dim ppParcelaPed As New Parcela_Pedido
Dim nUltimaParcelaGerada As Integer
nUltimaParcelaGerada = cnConexaoUniversal.Execute("select case when max(parcela) is null then 0 else max(parcela) end MaiorParcela from parcped where codigo=" & fpFormaPag.codigo)!MaiorParcela
nUltimaParcelaGerada = nUltimaParcelaGerada + 1

For i = 1 To clParcelasGeradas.Count
          
          dDataVencimento = clParcelasGeradas(i).DataVencimento
          nValorParcela = clParcelasGeradas(i).ValorParcela
          
          ppParcelaPed.codigo = fpFormaPag.codigo
          ppParcelaPed.Parcela = nUltimaParcelaGerada
          ppParcelaPed.Data = dDataVencimento
          ppParcelaPed.valor = nValorParcela
          ppParcelaPed.controle = fpFormaPag.controle
          ppParcelaPed.TipoDoc = fpFormaPag.TipoDoc
          ppParcelaPed.destino = fpFormaPag.destino
          ppParcelaPed.Cartao = fpFormaPag.Cartao
          ppParcelaPed.Avista = fpFormaPag.Avista
          ppParcelaPed.TipoRecebimento = fpFormaPag.TipoRecebimento
          
          If Not PedidoRegistrar_IncluirParcela_SQL(ppParcelaPed) Then Exit Function
          
          If fpFormaPag.destino = "Cheques Emitidos" Then
             
             Dim chChequePedido As New ChequesPed
             chChequePedido.Orc = fpFormaPag.codigo
             chChequePedido.Parcela = nUltimaParcelaGerada
             chChequePedido.Emissao = fpFormaPag.DataFat
             chChequePedido.Vencimento = dDataVencimento
             chChequePedido.valor = nValorParcela
             chChequePedido.controle = fpFormaPag.controle
             If Not PedidoRegistrar_IncluirChequePed(chChequePedido) Then Exit Function
          End If
          nUltimaParcelaGerada = nUltimaParcelaGerada + 1
           
Next


PedidoRegistrar_GerarParcelasFormaPagamento_SQL = True

Exit Function
kdjkfjdk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & cStringSQL & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "PedidoRegistrar_GerarParcelasFormaPagamento_SQL", vbInformation

End Function

Function PedidoRegistrar_IncluirParcela_SQL(ppParcelaPed As Parcela_Pedido) As Boolean
On Error GoTo kdjkfjdk

Dim cStringSQL As String

cStringSQL = "insert into parcped (idunico,codigo,parcela,data,valor,controle,tipodoc,destino,cartao,avista,tiporecebimento) values " & _
              "(" & GerarNovoCodigoTabela(cnConexaoUniversal.ConnectionString, "parcped") & "," & ppParcelaPed.codigo & ",'" & ppParcelaPed.Parcela & "','" & Format(ppParcelaPed.Data, "mm/dd/yy") & "'," & Replace(CStr(ppParcelaPed.valor), ",", ".") & _
              ",'" & ppParcelaPed.controle & "','" & ppParcelaPed.TipoDoc & "','" & ppParcelaPed.destino & _
              "','" & ppParcelaPed.Cartao & "','" & ppParcelaPed.Avista & "'," & ppParcelaPed.TipoRecebimento & ")"
                              
                              
cnConexaoUniversal.Execute cStringSQL

PedidoRegistrar_IncluirParcela_SQL = True

Exit Function
kdjkfjdk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & cStringSQL & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "PedidoRegistrar_IncluirParcela_SQL", vbInformation

End Function


Function PedidoRegistrar_IncluirFormaDePagamento_SQL(fpFormaPag As FormaDePagamento_Pedido) As Boolean
On Error GoTo kdjkfjdk

Dim cStringSQL As String
 
cStringSQL = "insert into pagtoped (idunico,codigo,codforma,forma,grupoforma,valor,datafat,destino,cartao,avista,dias,controle,VencimentoInicial,IntervaloEntreParcela,NumeroDeParcelas,TipoRecebimento) values " & _
                              "(" & GerarNovoCodigoTabela(cnConexaoUniversal.ConnectionString, "pagtoped") & "," & fpFormaPag.codigo & " ,'" & fpFormaPag.CodForma & "','" & fpFormaPag.Forma & _
                              "','" & fpFormaPag.GrupoForma & "'," & Replace(CStr(fpFormaPag.valor), ",", ".") & _
                              ",'" & Format(fpFormaPag.DataFat, "mm/dd/yy") & "','" & fpFormaPag.destino & "','" & fpFormaPag.Cartao & "','" & fpFormaPag.Avista & "'," & fpFormaPag.Dias & ",'" & fpFormaPag.controle & _
                              "','" & Format(fpFormaPag.VencimentoInicial, "mm/dd/yy") & "'," & fpFormaPag.IntervaloEntreParcela & "," & fpFormaPag.NumeroDeParcelas & "," & fpFormaPag.TipoRecebimento & " )"
                               
                              
cnConexaoUniversal.Execute cStringSQL

PedidoRegistrar_IncluirFormaDePagamento_SQL = True

Exit Function
kdjkfjdk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & cStringSQL & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "PedidoRegistrar_IncluirFormaDePagamento_SQL", vbInformation

End Function


Function PedidoRegistrar_FormaDePagamento_Acao(fpFormaPag As FormaDePagamento_Pedido) As Boolean
On Error GoTo kdjkfjdk


If Not PedidoRegistrar_IncluirFormaDePagamento_SQL(fpFormaPag) Then Exit Function

If Not PedidoRegistrar_GerarParcelasFormaPagamento_SQL(fpFormaPag) Then Exit Function

PedidoRegistrar_FormaDePagamento_Acao = True

Exit Function
kdjkfjdk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "PedidoRegistrar_FormaDePagamento_Acao", vbInformation

End Function
Function PedidoRegistrar_FormaDePagamento_Conexao(fpFormaPagPed As FormaDePagamento_Pedido) As Boolean
On Error GoTo skdskdjsk
Dim bRetornoAcao As Boolean
    
If Not InicializaConexao("FILE NAME=cnxdinnamus.cnx") Then Exit Function

bRetornoAcao = PedidoRegistrar_FormaDePagamento_Acao(fpFormaPagPed)
    
If Not TerminaConexao(Not bRetornoAcao) Then Exit Function
    
PedidoRegistrar_FormaDePagamento_Conexao = True
    
Exit Function
skdskdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "PedidoRegistrar_FormaDePagamento_Conexao", vbInformation
 
End Function

Function PedidoRegistrar_AlterarFormaDePagamento_Conexao(fpFormaPagPed As FormaDePagamento_Pedido) As Boolean
On Error GoTo skdskdjsk
Dim bRetornoAcao As Boolean

If Not InicializaConexao("FILE NAME=cnxdinnamus.cnx") Then Exit Function

bRetornoAcao = PedidoRegistrar_AlterarFormaDePagamento_Acao(fpFormaPagPed)
    
If Not TerminaConexao(Not bRetornoAcao) Then Exit Function
    
PedidoRegistrar_AlterarFormaDePagamento_Conexao = True
    
Exit Function
skdskdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "PedidoRegistrar_AlterarFormaDePagamento_Conexao", vbInformation
 
End Function
Function Pedido_Registrar_LimparItensErradosGrid_Conexao(nCodigoPedido As Long, Optional bLimparParcelasFrete As Boolean) As Boolean
On Error GoTo djsdksjk

Dim bRetornoAcao As Boolean

If Not InicializaConexao("FILE NAME=cnxdinnamus.cnx") Then Exit Function

bRetornoAcao = Pedido_Registrar_LimparItensErradosGrid_SQL(nCodigoPedido, bLimparParcelasFrete)
    
If Not TerminaConexao(Not bRetornoAcao) Then Exit Function
    
Pedido_Registrar_LimparItensErradosGrid_Conexao = True
    

Exit Function
djsdksjk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "Pedido_Registrar_LimparItensErradosGrid_Conexao", vbInformation

End Function
 
Function Pedido_Registrar_LimparItensErradosGrid_SQL(nCodigoPedido As Long, Optional bLimparParcelasFrete As Boolean) As Boolean
On Error GoTo djsdksjk

cnConexaoUniversal.Execute "delete from itensped where (descricao is null or codprod is null) and codigo=" & nCodigoPedido

If bLimparParcelasFrete Then
  cnConexaoUniversal.Execute "delete from pagtoped where TipoRecebimento=1 and codigo=" & nCodigoPedido
  
  cnConexaoUniversal.Execute "delete from parcped where TipoRecebimento=1 and codigo=" & nCodigoPedido
 
End If

Pedido_Registrar_LimparItensErradosGrid_SQL = True

Exit Function
djsdksjk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "Pedido_Registrar_LimparItensErradosGrid_SQL", vbInformation

End Function
 
 
 
  
 
Function PedidoRegistrar_AlterarFormaDePagamento_Acao(fpFormaPagPed As FormaDePagamento_Pedido) As Boolean
On Error GoTo skdskdjsk
Dim clParcelas As New ClParcela


If fpFormaPagPed.IntervaloEntreParcela > 0 Then
   Set clParcelas = PedidoRegistra_ListaDeParcelas_SemGeradorParcelas_SQL(fpFormaPagPed)
Else
   Set clParcelas = PedidoRegistra_ListaDeParcelas_ComGeradorParcelas_SQL(fpFormaPagPed)
End If

If clParcelas.Count = 0 Then Exit Function

If Not PedidoRegistrar_AlterarParcelas_SQL(fpFormaPagPed, clParcelas) Then Exit Function

If fpFormaPagPed.destino = "Cheques Emitidos" Then If Not PedidoRegistrar_AlterarParcelas_Cheques_SQL(fpFormaPagPed, clParcelas) Then Exit Function

PedidoRegistrar_AlterarFormaDePagamento_Acao = True
    
Exit Function
skdskdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "PedidoRegistrar_AlterarFormaDePagamento_Acao", vbInformation
 
End Function
 
Function PedidoRegistrar_AlterarParcelas_Cheques_SQL(fpFormaPagPed As FormaDePagamento_Pedido, clListaParcelas As ClParcela) As Boolean
On Error GoTo skdskdjsk

Dim rst_Parcelas As New ADODB.Recordset


rst_Parcelas.Open "select chaveid,valor from chequespedido where orc=" & fpFormaPagPed.codigo & " and controle='" & fpFormaPagPed.controle & "'", cnConexaoUniversal, adOpenDynamic, adLockOptimistic

With rst_Parcelas
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                  !valor = clListaParcelas(.AbsolutePosition).ValorParcela
                  .UpdateBatch adAffectAllChapters
                  .MoveNext
        Wend
     End If
End With


PedidoRegistrar_AlterarParcelas_Cheques_SQL = True
    
Exit Function
skdskdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "PedidoRegistrar_AlterarParcelas_Cheques_SQL", vbInformation
 
End Function
 
 
Function PedidoRegistrar_AlterarParcelas_SQL(fpFormaPagPed As FormaDePagamento_Pedido, clListaParcelas As ClParcela) As Boolean
On Error GoTo skdskdjsk

Dim rst_Parcelas As New ADODB.Recordset


rst_Parcelas.Open "select idunico,valor from parcPED where codigo=" & fpFormaPagPed.codigo & " and controle='" & fpFormaPagPed.controle & "'", cnConexaoUniversal, adOpenDynamic, adLockOptimistic

With rst_Parcelas
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                  !valor = clListaParcelas(.AbsolutePosition).ValorParcela
                  .UpdateBatch adAffectAllChapters
                  .MoveNext
        Wend
     End If
End With


PedidoRegistrar_AlterarParcelas_SQL = True
    
Exit Function
skdskdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "PedidoRegistrar_AlterarParcelas_SQL", vbInformation
 
End Function
 
 
 
 

Function PedidoRegistrar_IncluirChequePed(chPedido As ChequesPed) As Boolean
 
On Error GoTo kdjkfjdk
Dim cStringSQL As String

                 
cStringSQL = "insert into chequespedido(orc,parcela,emissao,depositar,valor,titular,controle) values " & _
             "('" & chPedido.Orc & "' ,'" & chPedido.Parcela & "' ,'" & Format(chPedido.Emissao, "mm/dd/yy") & _
              "','" & Format(chPedido.Vencimento, "mm/dd/yy") & "'," & Replace(Str(chPedido.valor), ",", ".") & " ,'" & chPedido.Titular & "' ,'" & chPedido.controle & "' )"
                              
cnConexaoUniversal.Execute cStringSQL

PedidoRegistrar_IncluirChequePed = True

Exit Function
kdjkfjdk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & cStringSQL & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "PedidoRegistrar_IncluirChequePed", vbInformation

 
End Function

Function Pedido_Registrar_FechaPedidoCompra_Acao(cpCompra As Compra, rstItensCompra As ADODB.Recordset, clDuplicatasApagarCompra As clDuplicatasApagar, clChequesEmitidosCompra As clCheques, clCaixaPedidoCompra As clCaixa, nFilial As Integer, Optional bConferencia As Boolean) As Boolean
On Error GoTo dkfjdkjfk

If Not Pedido_Registrar_FechaPedidoCompra_DadosPed_SQL(cpCompra) Then Exit Function
    
If Not BaixaEstoque("", rstItensCompra, cpCompra.codigo, "1", "Entrada por Compra", "E", cpCompra.loja, , , 2, nFilial, , True) Then Exit Function

If Not Pedido_Registrar_ManterEstoqueLote(cpCompra.codigo) Then Exit Function

If Not bConferencia Then
    For i = 1 To clDuplicatasApagarCompra.Count
        If Not Pedido_Registrar_IncluirDuplicataApagar(clDuplicatasApagarCompra(i)) Then Exit Function
    Next
    
    For i = 1 To clChequesEmitidosCompra.Count
        Dim nIdChequeCompra As Long
        
        If Not Pedido_Registrar_IncluirChequeEmitido(clChequesEmitidosCompra(i)) Then Exit Function
        
        nIdChequeCompra = Pedido_Registrar_ObterChaveID_Cheque(clChequesEmitidosCompra(i).Numero, clChequesEmitidosCompra(i).Parcela)
         
        If nIdChequeCompra = 0 Then Exit Function
        
        If Not Pedido_Registrar_IncluirOcorrenciaIniciaCheque(nIdChequeCompra, clChequesEmitidosCompra(i)) Then Exit Function
            
    Next
    
    For i = 1 To clCaixaPedidoCompra.Count
       If Not Pedido_Registrar_IncluirRegistroCaixa(clCaixaPedidoCompra(i)) Then Exit Function
    Next
End If
Pedido_Registrar_FechaPedidoCompra_Acao = True

Exit Function
dkfjdkjfk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & "Pedido_Registrar_FechaPedidoCompra_Acao", vbInformation


End Function
Function Pedido_Registrar_IncluirRegistroCaixa(caixaPedidoCompra As Caixa) As Boolean
On Error GoTo skdjskdj

Dim cmdCommandSQL As New ADODB.Command

 
With cmdCommandSQL
     .ActiveConnection = cnConexaoUniversal
     .CommandType = adCmdText
     .CommandText = "insert into Caixa (codigo,codigoorc,descricao,conta,tipo,data,valor,inicio,loja,historico,codcaixa,objetocaixa,controlecx) values " & _
                                         "(?,?,?,?,?,?,?,?,?,?,?,?,?)"
     .Parameters.Append .CreateParameter("codigo", adBigInt, , 10, GerarNovoCodigoTabela(cnConexaoUniversal.ConnectionString, "caixa"))
     .Parameters.Append .CreateParameter("codigoorc", adVarChar, , 10, caixaPedidoCompra.Codigoorc)
     .Parameters.Append .CreateParameter("descricao", adVarChar, , 100, Left(caixaPedidoCompra.descricao, 100))
     .Parameters.Append .CreateParameter("conta", adVarChar, , 20, caixaPedidoCompra.Conta)
     .Parameters.Append .CreateParameter("tipo", adVarChar, , 50, caixaPedidoCompra.tipo)
     .Parameters.Append .CreateParameter("data", adDate, , , caixaPedidoCompra.Data)
     .Parameters.Append .CreateParameter("valor", adCurrency, , , caixaPedidoCompra.valor)
     .Parameters.Append .CreateParameter("inicio", adChar, , 1, caixaPedidoCompra.inicio)
     .Parameters.Append .CreateParameter("loja", adInteger, , , caixaPedidoCompra.loja)
     .Parameters.Append .CreateParameter("historico", adVarChar, , 100, Left(caixaPedidoCompra.historico, 100))
     .Parameters.Append .CreateParameter("codcaixa", adInteger, , , caixaPedidoCompra.CODCAIXA)
     .Parameters.Append .CreateParameter("objetocaixa", adInteger, , , caixaPedidoCompra.ObjetoCaixa)
     .Parameters.Append .CreateParameter("controlecx", adVarChar, , 20, caixaPedidoCompra.ControleCx)
     .Execute
     

End With


Pedido_Registrar_IncluirRegistroCaixa = True

Exit Function
skdjskdj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "Pedido_Registrar_IncluirRegistroCaixa", vbInformation

End Function
Function Pedido_Registrar_IncluirOcorrenciaIniciaCheque(nIdChequeCompra As Long, chequeEmitidoCompra As cheques) As Boolean
On Error GoTo skdjskdj

Dim cmdCommandSQL As New ADODB.Command

With cmdCommandSQL
     
     .ActiveConnection = cnConexaoUniversal
     .CommandType = adCmdText
     .CommandText = "insert into movisituche (chaveunica,num,codsituacao1,nomesituacao,data,valor) values (?,?,?,?,?,?)"
     .Parameters.Append .CreateParameter("chaveunica", adInteger, , , GerarNovoCodigoTabela(cnConexaoUniversal.ConnectionString, "movisituche"))
     .Parameters.Append .CreateParameter("num", adInteger, , , nIdChequeCompra)
     .Parameters.Append .CreateParameter("codsituacao1", adVarChar, , 50, chequeEmitidoCompra.CodSituacao)
     .Parameters.Append .CreateParameter("nomesituacao", adVarChar, , 50, chequeEmitidoCompra.Situacao)
     .Parameters.Append .CreateParameter("data", adDate, , , chequeEmitidoCompra.DataMov)
     .Parameters.Append .CreateParameter("valor", adCurrency, , , chequeEmitidoCompra.valor)
     .Execute
      
End With

Pedido_Registrar_IncluirOcorrenciaIniciaCheque = True
Exit Function
skdjskdj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "Pedido_Registrar_IncluirOcorrenciaIniciaCheque", vbInformation
 

End Function
Function Pedido_Registrar_ObterChaveID_Cheque(cNumero As String, cParcela As String) As Long
On Error GoTo skdjskdj

Dim cmdCommandSQL As New ADODB.Command


With cmdCommandSQL
     .ActiveConnection = cnConexaoUniversal
     .CommandType = adCmdText
     .CommandText = "select ?=chaveid from cheque_emi where numero=? and parcela=?"
     .Parameters.Append .CreateParameter("Arg1", adBigInt, adParamReturnValue)
     .Parameters.Append .CreateParameter("numero", adVarChar, , 10, cNumero)
     .Parameters.Append .CreateParameter("parcela", adVarChar, , 50, cParcela)
     .Execute
     Pedido_Registrar_ObterChaveID_Cheque = IIf(IsNull(.Parameters(0).Value), 0, .Parameters(0).Value)
End With

 
Exit Function
skdjskdj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "Pedido_Registrar_ObterChaveID_Cheque", vbInformation
 
End Function
Function Pedido_Registrar_IncluirChequeEmitido(ChequeEmitidosCompra As cheques) As Boolean
On Error GoTo skdjskdjsk


Dim cmdCommandSQL As New ADODB.Command
With cmdCommandSQL
    
    .ActiveConnection = cnConexaoUniversal
    .CommandType = adCmdText
    .CommandText = "insert into cheque_emi (chaveid,numero,banco,agencia1,conta,numerocheque,valor,emissao,cpfcliente," & _
                                "nomecliente,codcliente,depositar,codsituacao,situacao,orc,parcela,datamov,loja) values (" & _
                                "?,?,?,?,?,?,?,?,?," & _
                                "?,?,?,?,?,?,?,?,?) "
    .Parameters.Append .CreateParameter("chaveid", adBigInt, , 10, GerarNovoCodigoTabela(cnConexaoUniversal.ConnectionString, "cheques_emi"))
    .Parameters.Append .CreateParameter("numero", adVarChar, , 10, ChequeEmitidosCompra.Numero)
    .Parameters.Append .CreateParameter("banco", adVarChar, , 50, ChequeEmitidosCompra.Banco)
    .Parameters.Append .CreateParameter("agencia1", adVarChar, , 50, ChequeEmitidosCompra.Agencia1)
    .Parameters.Append .CreateParameter("conta", adVarChar, , 50, ChequeEmitidosCompra.Conta)
    .Parameters.Append .CreateParameter("numerocheque", adVarChar, , 50, ChequeEmitidosCompra.NumeroCheque)
    .Parameters.Append .CreateParameter("valor", adCurrency, , , ChequeEmitidosCompra.valor)
    .Parameters.Append .CreateParameter("emissao", adDate, , , ChequeEmitidosCompra.Emissao)
    .Parameters.Append .CreateParameter("cpfcliente", adVarChar, , 50, ChequeEmitidosCompra.CPFCliente)
    .Parameters.Append .CreateParameter("nomeliente", adVarChar, , 50, Left(ChequeEmitidosCompra.NomeCliente, 50))
    .Parameters.Append .CreateParameter("codcliente", adVarChar, , 10, ChequeEmitidosCompra.CodCliente)
    .Parameters.Append .CreateParameter("depositar", adDate, , , ChequeEmitidosCompra.Depositar)
    .Parameters.Append .CreateParameter("codsituacao", adVarChar, , 10, ChequeEmitidosCompra.CodSituacao)
    .Parameters.Append .CreateParameter("situcao", adVarChar, , 50, ChequeEmitidosCompra.Situacao)
    .Parameters.Append .CreateParameter("orc", adVarChar, , 10, ChequeEmitidosCompra.Orc)
    .Parameters.Append .CreateParameter("parcela", adVarChar, , 50, ChequeEmitidosCompra.Parcela)
    .Parameters.Append .CreateParameter("datamov", adDate, , , ChequeEmitidosCompra.DataMov)
    .Parameters.Append .CreateParameter("loja", adInteger, , , ChequeEmitidosCompra.loja)
    .Execute
End With

Pedido_Registrar_IncluirChequeEmitido = True

Exit Function
skdjskdjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cmdCommandSQL.CommandText & Repli(vbCrLf, 4) & "Pedido_Registrar_IncluirChequeEmitido", vbInformation

End Function

Function Pedido_Registrar_IncluirDuplicataApagar(DuplicatasApagarCompra As DuplicatasApagar) As Boolean
On Error GoTo dksjdksjk
Dim cmdCommandSQL As New ADODB.Command
Dim nCodigoDuplicata As Long
 
With cmdCommandSQL
    .ActiveConnection = cnConexaoUniversal
    .CommandType = adCmdText
    .CommandText = "insert into Apagar(codigo,titulo,digito,codcliente,nome,codforma,forma,valor,valorrestante,notafiscal,DataEntrega," & _
                              "Emissao,vencimento,DataResto,TipoJuros,Incidencia,Juros,Loja,Situacao,CentroDeCusto) values (" & _
                              "?,?,?,?,?,?,?,?,?,?,?," & _
                              "?,?,?,?,?,?,?,?,?)"
    nCodigoDuplicata = GerarNovoCodigoTabela(cnConexaoUniversal.ConnectionString, "apagar")
    
    .Parameters.Append .CreateParameter("Codigo", adBigInt, , 50, nCodigoDuplicata)
    .Parameters.Append .CreateParameter("Titulo", adVarChar, , 50, DuplicatasApagarCompra.TITULO)
    .Parameters.Append .CreateParameter("Digito", adVarChar, , 10, DuplicatasApagarCompra.digito)
    .Parameters.Append .CreateParameter("CodCliente", adVarChar, , 10, DuplicatasApagarCompra.CodCliente)
    .Parameters.Append .CreateParameter("Nome", adVarChar, , 50, Left(DuplicatasApagarCompra.Nome, 50))
    .Parameters.Append .CreateParameter("CodForma", adVarChar, , 10, DuplicatasApagarCompra.CodForma)
    .Parameters.Append .CreateParameter("Forma", adVarChar, , 50, DuplicatasApagarCompra.Forma)
    .Parameters.Append .CreateParameter("Valor", adCurrency, , , DuplicatasApagarCompra.valor)
    .Parameters.Append .CreateParameter("ValorRestante", adCurrency, , , DuplicatasApagarCompra.Valorrestante)
    .Parameters.Append .CreateParameter("NotaFiscal", adVarChar, , 50, DuplicatasApagarCompra.NotaFiscal)
    .Parameters.Append .CreateParameter("DataEntrega", adDate, , , DuplicatasApagarCompra.DataEntrega)
    
    .Parameters.Append .CreateParameter("Emissao", adDate, , , DuplicatasApagarCompra.Emissao)
    .Parameters.Append .CreateParameter("Vencimento", adDate, , , DuplicatasApagarCompra.Vencimento)
    .Parameters.Append .CreateParameter("DataResto", adDate, , , DuplicatasApagarCompra.DataResto)
    .Parameters.Append .CreateParameter("TipoJuros", adSmallInt, , , DuplicatasApagarCompra.TipoJuros)
    .Parameters.Append .CreateParameter("Incidencia", adSmallInt, , , DuplicatasApagarCompra.Incidencia)
    .Parameters.Append .CreateParameter("Juros", adCurrency, , , DuplicatasApagarCompra.Juros)
    .Parameters.Append .CreateParameter("Loja", adInteger, , , DuplicatasApagarCompra.loja)
    .Parameters.Append .CreateParameter("Situacao", adVarChar, , 1, DuplicatasApagarCompra.Situacao)
    .Parameters.Append .CreateParameter("CentroDeCusto", adInteger, , 1, DuplicatasApagarCompra.CCusto)
    .Execute
End With
If DuplicatasApagarCompra.SituacaoDuplicata > 0 Then
   cnConexaoUniversal.Execute "insert into apagar_situacao(id,CodigoDuplicata,Data,SituacaoDuplicata) values (" & GerarNovoCodigoTabela(cnConexaoUniversal.ConnectionString, "apagar_situacao") & "," & nCodigoDuplicata & ",'" & Format(Date, "mm/dd/yy") & "'," & DuplicatasApagarCompra.SituacaoDuplicata & ")"
End If

Pedido_Registrar_IncluirDuplicataApagar = True

Exit Function
dksjdksjk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cmdCommandSQL.CommandText & Repli(vbCrLf, 4) & "Pedido_Registrar_IncluirDuplicataApagar", vbInformation
 
End Function
Function Pedido_Registrar_ValidarMovimentacaoCompra() As Boolean
On Error GoTo dkjsdksj

If Not AbrirConexaoUniversal() Then Exit Function

If cnConexaoUniversal.Execute("select count(*) TotReg from tipomovestoque where codigo=1 and Tipo='E'")!TotReg = 0 Then Exit Function

If Not FechaConexaoUniversal(True) Then Exit Function

Pedido_Registrar_ValidarMovimentacaoCompra = True

Exit Function
dkjsdksj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "Pedido_Registrar_ValidarMovimentacaoCompra", vbInformation

End Function
Function Pedido_Registrar_ValidarMovimentacaoExtornoCompra() As Boolean
On Error GoTo dkjsdksj

'Movimentação utilizada (Ajuste de saida)

If Not AbrirConexaoUniversal() Then Exit Function

If cnConexaoUniversal.Execute("select count(*) TotReg from tipomovestoque where codigo=4 and Tipo='S'")!TotReg = 0 Then Exit Function

If Not FechaConexaoUniversal(True) Then Exit Function

Pedido_Registrar_ValidarMovimentacaoExtornoCompra = True

Exit Function
dkjsdksj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "Pedido_Registrar_ValidarMovimentacaoExtornoCompra", vbInformation

End Function

Function Pedido_Registrar_FechaPedidoCompra_DadosPed_SQL(cpCompra As Compra) As Boolean
On Error GoTo dkfjdkjfk

Dim ppComandSQL As New ADODB.Command
With ppComandSQL

    .ActiveConnection = cnConexaoUniversal
    .CommandType = adCmdUnknown
    .CommandText = "update dadosped set cliente=?,codcliente=?,codvendedor=?,datadevolucao=?,DataPrevDevol=?, " & _
                          "desconto=?,descontoped=?,entrega=?,feito=?,icms=?,nrnota=?,percdesc=?,percdescped=?,recebido=?, " & _
                          "totalbruto=?,valoripi=?,vlfrete=?,vlout=?,vlrdesconto=?,vlricmsub=? , vlrtotalnr=?,vlseguro=?,vendedor=? ,loja=?,filial=?,TipoFrete=?,CredorFrete=? " & _
                          "where codigo=?"


    .Parameters.Append .CreateParameter("cliente", adVarChar, adParamInput, 50, Left(cpCompra.cliente, 50))
    .Parameters.Append .CreateParameter("codcliente", adVarChar, adParamInput, 50, cpCompra.CodCliente)
    .Parameters.Append .CreateParameter("codvendedor", adVarChar, adParamInput, 10, cpCompra.CodVendedor)
    .Parameters.Append .CreateParameter("datadevolucao", adDate, adParamInput, 8, cpCompra.DataDevolucao)
    .Parameters.Append .CreateParameter("DataPrevDevol", adDate, adParamInput, 8, cpCompra.DataPrevDevol)
    .Parameters.Append .CreateParameter("desconto", adCurrency, adParamInput, 8, cpCompra.Desconto)
    .Parameters.Append .CreateParameter("descontoped", adCurrency, adParamInput, 8, cpCompra.DescontoPed)
    .Parameters.Append .CreateParameter("entrega", adVarChar, adParamInput, 50, cpCompra.Entrega)
    .Parameters.Append .CreateParameter("feito", adVarChar, adParamInput, 1, cpCompra.Feito)
    .Parameters.Append .CreateParameter("icms", adCurrency, adParamInput, 8, cpCompra.ICMS)
    .Parameters.Append .CreateParameter("nrnota", adVarChar, adParamInput, 20, cpCompra.nrNota)
    .Parameters.Append .CreateParameter("percdesc", adCurrency, adParamInput, 8, cpCompra.PercDesc)
    .Parameters.Append .CreateParameter("percdescPed", adCurrency, adParamInput, 8, cpCompra.PercDescPEd)
    .Parameters.Append .CreateParameter("Recebido", adVarChar, adParamInput, 1, cpCompra.Recebido)
    .Parameters.Append .CreateParameter("totalbruto", adCurrency, adParamInput, 8, cpCompra.totalbruto)
    .Parameters.Append .CreateParameter("valoripi", adCurrency, adParamInput, 8, cpCompra.ValorIPI)
    .Parameters.Append .CreateParameter("vlfrete", adCurrency, adParamInput, 8, cpCompra.vlFrete)
    .Parameters.Append .CreateParameter("vlout", adCurrency, adParamInput, 8, cpCompra.vlOut)
    .Parameters.Append .CreateParameter("vlrDesconto", adCurrency, adParamInput, 8, cpCompra.vlrDesconto)
    .Parameters.Append .CreateParameter("vlricmsub", adCurrency, adParamInput, 8, cpCompra.vlricmsub)
    .Parameters.Append .CreateParameter("VlrTotalnr", adCurrency, adParamInput, 8, cpCompra.VlrTotalnr)
    .Parameters.Append .CreateParameter("vlSeguro", adCurrency, adParamInput, 8, cpCompra.vlSeguro)
    .Parameters.Append .CreateParameter("Vendedor", adVarChar, adParamInput, 50, cpCompra.Vendedor)
    .Parameters.Append .CreateParameter("Loja", adInteger, adParamInput, 8, cpCompra.loja)
    .Parameters.Append .CreateParameter("Filial", adInteger, adParamInput, 8, cpCompra.Filial)
    .Parameters.Append .CreateParameter("TipoFrete", adInteger, adParamInput, 8, cpCompra.TipoFrete)
    .Parameters.Append .CreateParameter("CredorFrete", adInteger, adParamInput, 8, cpCompra.CredorFrete)
    .Parameters.Append .CreateParameter("Codigo", adBigInt, adParamInput, 8, cpCompra.codigo)
    
    .Execute
End With


Pedido_Registrar_FechaPedidoCompra_DadosPed_SQL = True

Exit Function
dkfjdkjfk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & ppComandSQL.CommandText & Repli(vbCrLf, 4) & "Pedido_Registrar_FechaPedidoCompra_DadosPed_SQL", vbInformation
 

End Function
 

Function Pedido_Registra_ExtornarPedido_Acao(nCodigoCompra As Long, rstItens As ADODB.Recordset, nLoja As Integer, nFilial As Integer) As Boolean
On Error GoTo kjdfkdjk

If Not BaixaEstoque("", rstItens, CDbl(nCodigoCompra), "4", "Ajuste de Saida", "S", nLoja, , , 2, nFilial) Then Exit Function

If Not Pedido_Registrar_ExtornaPedido_EstoqueLote(rstItens) Then Exit Function

If Not Pedido_Registrar_ExtornaPedido_ExtornarRecebimento_SQL(nCodigoCompra) Then Exit Function

If Not Pedido_Registrar_ExtornaPedido_Compra_SQL(nCodigoCompra) Then Exit Function


Pedido_Registra_ExtornarPedido_Acao = True

Exit Function
kjdfkdjk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & "Pedido_Registra_ExtornarPedido_Acao", vbInformation

End Function

Function Pedido_Registrar_ExtornaPedido_EstoqueLote(rstItens As ADODB.Recordset) As Boolean
On Error GoTo ksdjskj
Dim rstDadosLoteItem As New ADODB.Recordset
With rstItens
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                  Set rstDadosLoteItem = cnConexaoUniversal.Execute("select id,idLote,qtLoteProduto from itensped_lote where idProduto=" & !idunico)
                  With rstDadosLoteItem
                       If .RecordCount > 0 Then
                          cnConexaoUniversal.Execute "update itensgradeproduto_lotes set qtUnidadeProduto=qtUnidadeProduto -" & Replace(CStr(!QtLoteProduto), ",", ".") & " where idLote='" & !idLote & "' and idProduto=" & rstItens!codprod
                          cnConexaoUniversal.Execute "delete from itensped_lote where id=" & rstDadosLoteItem!ID
                       End If
                  End With
                  
                  .MoveNext
        Wend
     End If
End With


Pedido_Registrar_ExtornaPedido_EstoqueLote = True

Exit Function
ksdjskj:
MsgBox Err.Description
End Function

Function Pedido_Registrar_ExtornaPedido_ExtornarRecebimento_SQL(nCodigoCompra As Long) As Boolean
On Error GoTo kjdfkdjk

Dim cStringSQL As String
Dim rstTmp As New ADODB.Recordset

Set rstTmp = cnConexaoUniversal.Execute("select destino from pagtoped where codigo=" & nCodigoCompra)


With rstTmp
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                  If IIf(IsNull(!destino), "", !destino) = "Contas a Pagar" Then
                     If Not Pedido_Registrar_ExtornaPedido_ExtornarRecebimento_Apagar_SQL(nCodigoCompra) Then Exit Function
                  ElseIf IIf(IsNull(!destino), "", !destino) = "Saida Caixa" Then
                         If Not Pedido_Registrar_ExtornaPedido_ExtornarRecebimento_Dinheiro_SQL(nCodigoCompra) Then Exit Function
                  ElseIf IIf(IsNull(!destino), "", !destino) = "Cheques Emitidos" Then
                         If Not Pedido_Registrar_ExtornaPedido_ExtornarRecebimento_ChequesEmitidos_SQL(nCodigoCompra) Then Exit Function
                  End If
                  .MoveNext
        Wend
     End If
End With

Pedido_Registrar_ExtornaPedido_ExtornarRecebimento_SQL = True

Exit Function
kjdfkdjk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Pedido_Registrar_ExtornaPedido_ExtornarRecebimento_SQL", vbInformation


End Function
Function Pedido_Registrar_ExtornaPedido_Compra_SQL(nCodigoCompra As Long) As Boolean
On Error GoTo kjdfkdjk

Dim cStringSQL As String
cStringSQL = "delete from dadosped where codigo=?"
Dim ppComandSQL As New ADODB.Command
With ppComandSQL

    .ActiveConnection = cnConexaoUniversal
    .CommandType = adCmdUnknown
    .CommandText = cStringSQL
    .Parameters.Append .CreateParameter("codigo", adBigInt, adParamInput, , nCodigoCompra)
    .Execute
End With

Pedido_Registrar_ExtornaPedido_Compra_SQL = True


Exit Function
kjdfkdjk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Pedido_Registrar_ExtornaPedido_Compra_SQL", vbInformation


End Function



Function Pedido_Registrar_ExtornaPedido_ExtornarRecebimento_Dinheiro_SQL(nCodigoCompra As Long) As Boolean
On Error GoTo kjdfkdjk

Dim cStringSQL As String
cStringSQL = "delete from caixa where codigoorc=?"
Dim ppComandSQL As New ADODB.Command
With ppComandSQL

    .ActiveConnection = cnConexaoUniversal
    .CommandType = adCmdUnknown
    .CommandText = cStringSQL
    .Parameters.Append .CreateParameter("codigoorc", adVarChar, adParamInput, 50, Trim(CStr(nCodigoCompra)) & "-C")
    .Execute
End With

Pedido_Registrar_ExtornaPedido_ExtornarRecebimento_Dinheiro_SQL = True


Exit Function
kjdfkdjk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Pedido_Registrar_ExtornaPedido_ExtornarRecebimento_Dinheiro_SQL", vbInformation


End Function




Function Pedido_Registrar_ExtornaPedido_ExtornarRecebimento_ChequesEmitidos_SQL(nCodigoCompra As Long) As Boolean
On Error GoTo kjdfkdjk

Dim cStringSQL As String
cStringSQL = "delete from cheque_emi where numero=?"
Dim ppComandSQL As New ADODB.Command
With ppComandSQL

    .ActiveConnection = cnConexaoUniversal
    .CommandType = adCmdUnknown
    .CommandText = cStringSQL
    .Parameters.Append .CreateParameter("numero", adVarChar, adParamInput, 50, Trim(CStr(nCodigoCompra)) & "-C")
    .Execute
End With

Pedido_Registrar_ExtornaPedido_ExtornarRecebimento_ChequesEmitidos_SQL = True


Exit Function
kjdfkdjk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Pedido_Registrar_ExtornaPedido_ExtornarRecebimento_ChequesEmitidos_SQL", vbInformation


End Function

Function Pedido_Registrar_ExtornaPedido_ExtornarRecebimento_Apagar_SQL(nCodigoCompra As Long) As Boolean
On Error GoTo kjdfkdjk

Dim cStringSQL As String
cStringSQL = "delete from apagar where titulo=?"
Dim ppComandSQL As New ADODB.Command
With ppComandSQL

    .ActiveConnection = cnConexaoUniversal
    .CommandType = adCmdUnknown
    .CommandText = cStringSQL
    .Parameters.Append .CreateParameter("titulo", adVarChar, adParamInput, 50, Trim(CStr(nCodigoCompra)) & "-C")
    .Execute
End With

Pedido_Registrar_ExtornaPedido_ExtornarRecebimento_Apagar_SQL = True


Exit Function
kjdfkdjk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Pedido_Registrar_ExtornaPedido_ExtornarRecebimento_Apagar_SQL", vbInformation


End Function


 
Function Pedido_Registrar_VerificarNumeroDaNota(nIdRegistro As Long, cNumeroNota As String, nLoja As Integer, nCodigoFornecedor As Long) As Boolean
On Error GoTo dkjsdksj

If Not AbrirConexaoUniversal() Then Exit Function

If cnConexaoUniversal.Execute("select count(*) TotReg from dadosped where codcliente='" & nCodigoFornecedor & "' and nrnota='" & cNumeroNota & "' and loja=" & nLoja & " and codigo <>" & nIdRegistro)!TotReg > 0 Then Exit Function

If Not FechaConexaoUniversal(True) Then Exit Function

Pedido_Registrar_VerificarNumeroDaNota = True

Exit Function
dkjsdksj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "Pedido_Registrar_VerificarNumeroDaNota", vbInformation

End Function
Function Pedido_Registrar_VerificarLoteItens(nCodigoNota As Long) As Collection
On Error GoTo kjkdjdks
Dim clItensComQtLoteInsuficiente As New Collection

AbrirConexaoUniversal True

Set clItensComQtLoteInsuficiente = Pedido_Registrar_VerificarLoteItens_Acao(nCodigoNota)

FechaConexaoUniversal , True

Set Pedido_Registrar_VerificarLoteItens = clItensComQtLoteInsuficiente

Exit Function
kjkdjdks:
MsgBox Err.Description
End Function
Function Pedido_Registrar_VerificarLoteItens_Acao(nCodigoNota As Long) As Collection
On Error GoTo kjkdjdks
Dim rstItens As New ADODB.Recordset
Dim clItensComQtLoteInsuficiente As New Collection
Dim nQtLote As Currency

Set rstItens = cnConexaoUniversal.Execute("select ip.descricao, ip.idunico,ip.quantidade from itensped ip  " & _
                                          "inner join itensgradeproduto ig on ig.chaveunica=ip.codprod " & _
                                          "inner join cadproduto cp on cp.chaveunica=ig.codigo " & _
                                          "where ip.codigo=" & nCodigoNota & " and cp.lote=1")
With rstItens
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                   nQtLote = Pedido_Registrar_VerificarLoteItens_SomaQtLote(!idunico)
                   If nQtLote <> !Quantidade Then
                      clItensComQtLoteInsuficiente.Add CStr(!descricao)
                   End If
                  .MoveNext
        Wend
     End If
End With


Set Pedido_Registrar_VerificarLoteItens_Acao = clItensComQtLoteInsuficiente

Exit Function
kjkdjdks:
MsgBox Err.Description
End Function

Function Pedido_Registrar_VerificarLoteItens_SomaQtLote(nIdProduto As Long) As Currency
On Error GoTo skdskjdsk
Dim rstTemp As New ADODB.Recordset
Dim nRetorno As Currency
Dim cStringSQL As String

cStringSQL = "SELECT sum(ipl.QtLoteProduto) as TotalQt " & _
             " from itensped_lote ipl where ipl.IdProduto=" & nIdProduto

Set rstTemp = cnConexaoUniversal.Execute(cStringSQL)

With rstTemp
     nRetorno = IIf(IsNull(!TotalQT), -1, !TotalQT)
End With

Pedido_Registrar_VerificarLoteItens_SomaQtLote = nRetorno

Exit Function
skdskjdsk:
MsgBox Err.Description
End Function

Function Pedido_Registrar_ManterEstoqueLote(nCodigoDadosPed As Long) As Boolean
On Error GoTo skdjsk
Dim rstItens As New ADODB.Recordset

Set rstItens = cnConexaoUniversal.Execute("SELECT ip.codprod,ipl.QtLoteProduto, ipl.idLote " & _
               " from itensped ip " & _
               " inner join itensped_lote ipl " & _
               " on ipl.IdProduto=ip.idUnico " & _
               " where ip.codigo=" & nCodigoDadosPed)

With rstItens
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                  If Pedido_Registrar_ManterEstoqueLote_VerificarExistenciaLote(!idLote, !codprod) Then
                      cnConexaoUniversal.Execute "update itensgradeproduto_lotes set QtUnidadeProduto=QtUnidadeProduto+" & Replace(CStr(!QtLoteProduto), ",", ".") & " where idLote='" & !idLote & "' and idProduto=" & !codprod
                  Else
                    cnConexaoUniversal.Execute "insert into itensgradeproduto_lotes(IdProduto,idLote,QtUnidadeProduto) values (" & !codprod & ",'" & !idLote & "'," & Replace(CStr(!QtLoteProduto), ",", ".") & ")"
                  End If
                  .MoveNext
        Wend
     End If

End With


Pedido_Registrar_ManterEstoqueLote = True

Exit Function
skdjsk:
MsgBox Err.Description
End Function

Function Pedido_Registrar_ManterEstoqueLote_VerificarExistenciaLote(cIdLote As String, nIdProduto) As Boolean
On Error GoTo skdjsk

If cnConexaoUniversal.Execute("select 1 from itensgradeproduto_lotes where idProduto=" & nIdProduto & " and IdLote='" & cIdLote & "'").RecordCount > 0 Then _
   Pedido_Registrar_ManterEstoqueLote_VerificarExistenciaLote = True

Exit Function
skdjsk:
MsgBox Err.Description
End Function


Function Pedido_GravarPedido(cpCompraPedido As Compra) As Boolean
On Error GoTo skdjsk

If Not Pedido_Registrar_FechaPedidoCompra_DadosPed_SQL(cpCompraPedido) Then Exit Function


Pedido_GravarPedido = True

Exit Function
skdjsk:
MsgBox Err.Description
End Function
