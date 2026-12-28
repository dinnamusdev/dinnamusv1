Attribute VB_Name = "metodos_inventario"
Function Inventario_IncluirDadosInvent_SQL(clIncInventario As clInventario) As Long
On Error GoTo dkjsdkjsk
Dim cStringSQL As String

 

cStringSQL = "insert into dadosinvent(loja,datainicio,responsavel,filial) values (" & clIncInventario.loja & ",'" & Format(clIncInventario.DataInicio, "mm/dd/yy") & "','" & clIncInventario.Responsavel & "'," & clIncInventario.Filial & ")"

cnConexaoUniversal.Execute cStringSQL

cStringSQL = "select max(codigo) Codigo from dadosinvent where loja=" & clIncInventario.loja & " and datainicio='" & Format(clIncInventario.DataInicio, "mm/dd/yy") & "' and filial=" & clIncInventario.Filial

Inventario_IncluirDadosInvent_SQL = cnConexaoUniversal.Execute(cStringSQL)!codigo

Exit Function
dkjsdkjsk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Inventario_IncluirDadosInvent_SQL", vbInformation

End Function

Function Inventario_IncluirDadosInvent_Acao(clInventIncluir As clInventario) As Long
On Error GoTo ksdjskj
Dim nCodigoInventario As Long

cnConexaoUniversal.BeginTrans

nCodigoInventario = Inventario_IncluirDadosInvent_SQL(clInventIncluir)

If nCodigoInventario > 0 And cnConexaoUniversal.Errors.Count = 0 Then
   cnConexaoUniversal.CommitTrans
Else
   cnConexaoUniversal.RollbackTrans
End If

Inventario_IncluirDadosInvent_Acao = nCodigoInventario

Exit Function
ksdjskj:
MsgBox Err.Description

End Function

Function Inventario_Processar_Acao(nCodigoInventario As Long) As Boolean

On Error GoTo skdjskdjsk
 
If Not Inventario_Processar_LimparResultado_SQL(nCodigoInventario) Then Exit Function

If Not Inventario_Processar_AtualizarResultado(nCodigoInventario) Then Exit Function

Inventario_Processar_Acao = True

Exit Function
skdjskdjsk:
MsgBox Err.Description

End Function
 Function Inventario_ExcluirInventario_Acao(nCodigoInventario As Long) As Boolean
On Error GoTo sdkjsdkjsk

cnConexaoUniversal.BeginTrans
 
If Not Inventario_ExcluirInventario_SQL(nCodigoInventario) Then
   cnConexaoUniversal.RollbackTrans
   Exit Function
Else
   cnConexaoUniversal.CommitTrans
End If


Inventario_ExcluirInventario_Acao = True

Exit Function
sdkjsdkjsk:
MsgBox Err.Description

End Function
Function Inventario_ExcluirInventario_SQL(nCodigoInventario As Long) As Boolean
On Error GoTo asdkjkd

Dim cStringSQL As String

cStringSQL = "delete from dadosinvent where codigo=" & nCodigoInventario

cnConexaoUniversal.Execute cStringSQL

Inventario_ExcluirInventario_SQL = True

Exit Function
asdkjkd:
   
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & cStringSQL & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "Inventario_ExcluirInventario_SQL", vbInformation

End Function
Function Inventario_ExcluirItemInventario_SQL(nIdUnicoItem As Long) As Boolean
On Error GoTo asdkjkd

Dim cStringSQL As String

cStringSQL = "delete from itensinvent where idunico=" & nIdUnicoItem

cnConexaoUniversal.BeginTrans

cnConexaoUniversal.Execute cStringSQL
If cnConexaoUniversal.Errors.Count > 0 Then
   cnConexaoUniversal.RollbackTrans
Else
   cnConexaoUniversal.CommitTrans
End If

Inventario_ExcluirItemInventario_SQL = True

Exit Function
asdkjkd:
   
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & cStringSQL & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "Inventario_ExcluirItemInventario_SQL", vbInformation


End Function
Function Inventario_ExcluirInventario_ConsultaItensRegistrados_SQL(nCodigoInventario As Long) As Integer
On Error GoTo asdkjkd

'Retorno 0 - Pode Apagar
'Retorno 1 - Tem Itens
'Retorno 2 - Tem Itens/Resultado

Dim cStringSQL As String
Dim nRetornoFuncao As Integer
 
cStringSQL = "select count(*) TotalRegistros from itensinvent where codigoinventario=" & nCodigoInventario

If cnConexaoUniversal.Execute(cStringSQL)!TotalRegistros > 0 Then
   nRetornoFuncao = 2
Else
    cStringSQL = "select count(*) TotalRegistros from itensinvent where codigoinventario=" & nCodigoInventario
    If cnConexaoUniversal.Execute(cStringSQL)!TotalRegistros > 0 Then
       nRetornoFuncao = 1
    End If
End If
If nRetornoFuncao = 0 Then nRetornoFuncao = -1

Inventario_ExcluirInventario_ConsultaItensRegistrados_SQL = nRetornoFuncao

Exit Function
asdkjkd:
   
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & cStringSQL & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "Inventario_ExcluirInventario_ConsultaItensRegistrados_SQL", vbInformation

End Function

Function Inventario_Processar_AtualizarResultado(nCodigoInventario As Long) As Boolean
 On Error GoTo asdkjkd
Dim cStringSQL As String
 

cStringSQL = "insert into resultadoinv (codigoinvent,loja,codigo,descricao,cor,tam,codbarra,qtestoque,qtinvet,QTDIF)" & _
 "select di.codigo CodigoInventario,di.loja, iv.codigo ,iv.descricao,iv.cor,iv.tam,iv.codigobarra, " & _
 "case when ( case when di.filial=0 then ig.estoqueinicial else ef.estoque end ) is null then 0 else " & _
 "(case when di.filial=0 then ig.estoqueinicial else ef.estoque end) end, sum(iv.qt) TotalContagem, " & _
 "sum(iv.qt)-(case when (case when di.filial=0 then ig.estoqueinicial else ef.estoque end) is null then 0 else " & _
 "(case when di.filial=0 then ig.estoqueinicial else ef.estoque end) end)  diferenca " & _
 "from dadosinvent di " & _
 "inner join itensinvent iv " & _
 "on di.codigo=iv.codigoinventario " & _
 "inner join itensgradeproduto ig " & _
 "on ig.chaveunica=iv.codigo " & _
 "left outer join estoquefilial ef " & _
 "on ef.codigoproduto=ig.chaveunica and ef.codigofilial=di.filial " & _
 "Where di.codigo = " & nCodigoInventario & _
 " group by di.codigo ,di.loja," & _
 "iv.codigo ,iv.descricao,iv.cor,iv.tam,iv.codigobarra," & _
 "ef.estoque , ig.Estoqueinicial , di.filial  "
  
cnConexaoUniversal.Execute cStringSQL
 
cStringSQL = "update dadosinvent set feito='S' where codigo=" & nCodigoInventario

cnConexaoUniversal.Execute cStringSQL
 
Inventario_Processar_AtualizarResultado = True
  
 
Exit Function
asdkjkd:
  
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & cStringSQL & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "Inventario_Processar_AtualizarResultado", vbInformation


End Function
Function Inventario_IncluirItem_SQL(ivItemInventario As ItemInventario) As Boolean
On Error GoTo asdkjkd
 
Dim cStringSQL As String
 
With ivItemInventario
     cStringSQL = "insert into Itensinvent (codigoinventario,codigo,descricao,codigobarra,cor,tam,computador,qt,loja) values (" & _
    .CodigoInventario & "," & .codigo & ",'" & .descricao & _
   "','" & .CodigoBarra & "','" & .COR & "','" & .Tam & "','" & .computador & "'," & Replace(CStr(.Qt), ",", ".") & "," & .loja & ") "
End With

cnConexaoUniversal.Execute cStringSQL
  
Inventario_IncluirItem_SQL = True
   
Exit Function
asdkjkd:
  
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & cStringSQL & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "Inventario_IncluirItem_SQL", vbInformation

End Function
Function Inventario_Processar_LimparResultado_SQL(nCodigoInventario As Long) As Boolean
 On Error GoTo asdkjkd
 
 Dim cStringSQL As String
 
 cStringSQL = "delete from resultadoinv where codigoinvent=" & nCodigoInventario
 
 cnConexaoUniversal.Execute cStringSQL
  
 Inventario_Processar_LimparResultado_SQL = True
   
Exit Function
asdkjkd:
  
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & cStringSQL & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "Inventario_Processar_LimparResultado_SQL", vbInformation

End Function



Function Inventario_Consultar_SQL(nCodigoInventario As Long) As clInventario
On Error GoTo skdjskj
Dim cStringSQL As String
Dim RST_TMP As New ADODB.Recordset
Dim iInventario As New clInventario

Set RST_TMP = cnConexaoUniversal.Execute("select * from dadosinvent where codigo=" & nCodigoInventario)
If RST_TMP.RecordCount = 0 Then
   Exit Function
End If
   


With iInventario
     .codigo = nCodigoInventario
     .DataInicio = RST_TMP!DataInicio
     .Filial = RST_TMP!Filial
     .loja = RST_TMP!loja
     If RST_TMP!Filial > 0 Then
        .NomeFilial = cnConexaoUniversal.Execute("select nomefilial from filial where codigofilial=" & RST_TMP!Filial)!NomeFilial
     Else
        .NomeFilial = "<< Local Padrão >>"
     End If
     .Feito = IIf(IsNull(RST_TMP!Feito), "", RST_TMP!Feito)
     .Responsavel = IIf(IsNull(RST_TMP!Responsavel), "", RST_TMP!Responsavel)
End With
Set Inventario_Consultar_SQL = iInventario

Exit Function
skdjskj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & cStringSQL & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "Inventario_Consultar_SQL", vbInformation

End Function

Function Processar_Inventario_Acao(nCodigoInventario As Long, nCodigoFilial As Integer, nLoja As Integer) As Boolean
On Error GoTo skdjskj
Dim nCodigoInvEntrada As Long
Dim nCodigoInvSaida As Long
Dim nCodigoInvSaidaZerar As Long
Dim nCodigoInvEntradaZerar As Long

If Not Processar_Inventario_VerificarMovimentacoes() Then Exit Function

nCodigoInvEntrada = Atendimento_CriaDetalheMovimentacao(7, nCodigoInventario, 0, False, 3, nCodigoFilial)

If nCodigoInvEntrada = 0 Then Exit Function

nCodigoInvSaida = Atendimento_CriaDetalheMovimentacao(8, nCodigoInventario, 0, False, 3, nCodigoFilial)

If nCodigoInvSaida = 0 Then Exit Function

If Not Processar_Inventario_Resultado(nCodigoInventario, nCodigoFilial, nCodigoInvEntrada, nCodigoInvSaida, nLoja) Then Exit Function

nCodigoInvEntradaZerar = Atendimento_CriaDetalheMovimentacao(5, nCodigoInventario, 0, False, 3, nCodigoFilial)

If nCodigoInvEntradaZerar = 0 Then Exit Function

nCodigoInvSaidaZerar = Atendimento_CriaDetalheMovimentacao(6, nCodigoInventario, 0, False, 3, nCodigoFilial)

If nCodigoInvSaidaZerar = 0 Then Exit Function

If Not Processar_Inventario_ZeraNaoContabilizados(nCodigoInventario, nCodigoFilial, nCodigoInvEntradaZerar, nCodigoInvSaidaZerar, nLoja) Then Exit Function

If Not Processar_Inventario_FecharInventario_SQL(nCodigoInventario) Then Exit Function

Processar_Inventario_Acao = True

Exit Function

skdjskj:
MsgBox Err.Description

  
End Function
Function Processar_Inventario_FecharInventario_SQL(nCodigoInventario As Long) As Boolean
On Error GoTo asdkjkd
 
Dim cStringSQL As String

cStringSQL = "update dadosinvent set feito='P', datafim='" & Format(Date, "mm/dd/yy") & "' where codigo=" & nCodigoInventario

cnConexaoUniversal.Execute cStringSQL
  
Processar_Inventario_FecharInventario_SQL = True
   
Exit Function
asdkjkd:
  
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & cStringSQL & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "Processar_Inventario_FecharInventario_SQL", vbInformation

End Function
Function Processar_Inventario_ZeraNaoContabilizados(nCodigoInventario As Long, nCodigoFilial As Integer, nCodigoInvEntrada As Long, nCodigoInvSaida As Long, nLoja As Integer) As Boolean
On Error GoTo kjkdjfkd

Dim tmpResultado As New ADODB.Recordset
Dim cStringSQL As String
Dim nCodigoProduto As Long
Dim nCodigoMovInv As Long
Dim cTipoMovEst  As String
Dim cNomeMovEst As String
Dim nCodMovEst As String
Dim nQtEstoque As Currency
If nCodigoFilial > 0 Then
   cStringSQL = "select estoquefilial.codigoproduto, estoquefilial.estoque " & _
                                              "From estoquefilial " & _
                                              "Where estoquefilial.codigofilial = " & nCodigoFilial & _
                                              "    and estoquefilial.codigoproduto not in " & _
                                              "    ( select codigo from resultadoinv where codigoinvent=" & nCodigoInventario & ")" & _
                                              "order by  estoquefilial.codigoproduto"
Else
   cStringSQL = "select ig.chaveunica CodigoProduto, ig.estoqueinicial Estoque " & _
                                              "From itensgradeproduto ig " & _
                                              "Where ig.loja = " & nLoja & _
                                              "    and not ig.chaveunica in " & _
                                              "    ( select codigo from resultadoinv where codigoinvent=" & nCodigoInventario & ")" & _
                                              "order by  ig.chaveunica"
End If

Set tmpResultado = cnConexaoUniversal.Execute(cStringSQL)

With tmpResultado
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                   nQtEstoque = IIf(IsNull(!Estoque), 0, !Estoque)
                   nCodigoProduto = !codigoproduto
                   If nQtEstoque < 0 Then  'Realiza Entrada
                      nCodigoMovInv = nCodigoInvEntrada
                      nCodMovEst = "5"
                      cTipoMovEst = "E"
                      cNomeMovEst = "Zerar Estoque - (Entrada)"
                      
                   ElseIf nQtEstoque > 0 Then 'Realiza Saida
                           nCodigoMovInv = nCodigoInvSaida
                           nCodMovEst = "6"
                           cTipoMovEst = "S"
                           cNomeMovEst = "Zerar Estoque - (Saida)"
                        
                   End If
                   If nQtEstoque <> 0 Then
                        If Not Atendimento_RegistraItensMovEstoque(nCodigoMovInv, nCodigoProduto, nCodMovEst, _
                               cNomeMovEst, cTipoMovEst, Date, Abs(nQtEstoque), nLoja) Then Exit Function
                              
                        If Not Atendimento_BaixaEstoque(nCodigoProduto, Abs(nQtEstoque), cTipoMovEst) Then Exit Function
                        
                        If nCodigoFilial > 0 Then
                           If Not Atendimento_BaixaEstoque_Filial(nCodigoProduto, Abs(nQtEstoque), cTipoMovEst, nCodigoFilial, nLoja) Then Exit Function
                        End If
                   End If
                   
                  .MoveNext
        Wend
     End If
End With




Processar_Inventario_ZeraNaoContabilizados = True

Exit Function
kjkdjfkd:
MsgBox Err.Description

End Function
Function Processar_Inventario_Resultado(nCodigoInventario As Long, nCodigoFilial As Integer, nCodigoInvEntrada As Long, nCodigoInvSaida As Long, nLoja As Integer) As Boolean
On Error GoTo kjkdjfkd

Dim tmpResultado As New ADODB.Recordset
Dim nQtInventario As Currency
Dim nQtDIF As Currency
Dim nCodigoProduto As Long
Dim nCodigoMovInv As Long
Dim cTipoMovEst  As String
Dim cNomeMovEst As String
Dim nCodMovEst As String
Set tmpResultado = cnConexaoUniversal.Execute("select * from resultadoinv where codigoinvent=" & nCodigoInventario & " order by codbarra")

With tmpResultado
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                   nQtInventario = IIf(IsNull(!qtinvet), 0, !qtinvet)
                   nQtDIF = IIf(IsNull(!qtdif), 0, !qtdif)
                   nCodigoProduto = !codigo
                   If nQtDIF > 0 Then  'Realiza Entrada
                      nCodigoMovInv = nCodigoInvEntrada
                      nCodMovEst = "7"
                      cTipoMovEst = "E"
                      cNomeMovEst = "Ajuste do Inventario - (Entrada)"
                      
                   ElseIf nQtDIF < 0 Then 'Realiza Saida
                           nCodigoMovInv = nCodigoInvSaida
                           nCodMovEst = "8"
                           cTipoMovEst = "S"
                           cNomeMovEst = "Ajuste do Inventario - (Saida)"
                        
                   End If
                   If nQtDIF <> 0 Then
                      If Not Atendimento_RegistraItensMovEstoque(nCodigoMovInv, nCodigoProduto, nCodMovEst, _
                            cNomeMovEst, cTipoMovEst, Date, Abs(nQtDIF), nLoja) Then Exit Function
                          
                      If Not Atendimento_BaixaEstoque(nCodigoProduto, Abs(nQtDIF), cTipoMovEst) Then Exit Function
                    
                      If nCodigoFilial > 0 Then
                         If Not Atendimento_BaixaEstoque_Filial(nCodigoProduto, Abs(nQtDIF), cTipoMovEst, nCodigoFilial, nLoja) Then Exit Function
                      End If
                   End If
                   
                  .MoveNext
        Wend
     End If
End With




Processar_Inventario_Resultado = True

Exit Function
kjkdjfkd:
MsgBox Err.Description

End Function
 
Function Processar_Inventario_VerificarMovimentacoes() As Boolean
On Error GoTo dkjsjdk

Dim tmeTipoMov As New clTipoMovimentacaoEstoque

With tmeTipoMov
    .codigo = 7
    .nome = "Ajuste do Inventario - (Entrada)"
    .tipo = "E"
End With

If Atendimento_VerificarMovimentacao_SQL(tmeTipoMov).codigo <> tmeTipoMov.codigo Then
   MsgBox "A movimentação de estoque :" & vbCrLf & vbCrLf & "(7) - Ajuste do Inventario - (Entrada)" & vbCrLf & vbCrLf & _
   "Não foi localizada na tabela de movimentação de estoque" & vbCrLf & "Corrija o problema e tente novamente", vbInformation, "Inventario"
   Exit Function
End If

With tmeTipoMov
    .codigo = 8
    .nome = "Ajuste do Inventario - (Saida)"
    .tipo = "S"
End With

If Atendimento_VerificarMovimentacao_SQL(tmeTipoMov).codigo <> tmeTipoMov.codigo Then
   MsgBox "A movimentação de estoque :" & vbCrLf & vbCrLf & "(8) - Ajuste do Inventario - (Saida)" & vbCrLf & vbCrLf & _
   "Não foi localizada na tabela de movimentação de estoque" & vbCrLf & "Corrija o problema e tente novamente", vbInformation, "Inventário"
   Exit Function
End If

With tmeTipoMov
    .codigo = 5
    .nome = "Zerar Estoque - (Entrada)"
    .tipo = "E"
End With

If Atendimento_VerificarMovimentacao_SQL(tmeTipoMov).codigo <> tmeTipoMov.codigo Then
   MsgBox "A movimentação de estoque :" & vbCrLf & vbCrLf & "(5) - Zerar Estoque - (Entrada)" & vbCrLf & vbCrLf & _
   "Não foi localizada na tabela de movimentação de estoque" & vbCrLf & "Corrija o problema e tente novamente", vbInformation, "Inventário"
   Exit Function
End If

With tmeTipoMov
    .codigo = 6
    .nome = "Zerar Estoque - (Saida)"
    .tipo = "S"
End With

If Atendimento_VerificarMovimentacao_SQL(tmeTipoMov).codigo <> tmeTipoMov.codigo Then
   MsgBox "A movimentação de estoque :" & vbCrLf & vbCrLf & "(6) - Zerar Estoque - (Saida)" & vbCrLf & vbCrLf & _
   "Não foi localizada na tabela de movimentação de estoque" & vbCrLf & "Corrija o problema e tente novamente", vbInformation, "Inventário"
   Exit Function
End If




Processar_Inventario_VerificarMovimentacoes = True

Exit Function
dkjsjdk:
MsgBox Err.Description
End Function


Function Processar_Inventario(nCodigoInventario As Long) As Boolean
On Error GoTo skdjskj
Dim bRetornoAcao As Boolean

cnConexaoUniversal.BeginTrans

bRetornoAcao = Inventario_Processar_Acao(nCodigoInventario)

If Not bRetornoAcao Or cnConexaoUniversal.Errors.Count > 0 Then
   cnConexaoUniversal.RollbackTrans
   Exit Function
Else
   cnConexaoUniversal.CommitTrans
   Processar_Inventario = True
End If


Exit Function
skdjskj:
MsgBox Err.Description
End Function

