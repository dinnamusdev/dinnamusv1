Attribute VB_Name = "Module3"
Public pProdutoSelecionado  As FUNCOES_EXTRAS.Produto
Function LocalizacaoRapidaProduto(cTextoBusca As String, nLojaLocalizacaoRapida As Integer, bPermitirVendaSemEstoque As Boolean, nTabelaPreco As Integer, nIG_Chaveunica As Long, Optional nIDLinhaItens As Long, Optional nQtSolicitada As Currency, Optional bManterFormVisivel As Boolean, Optional bSolicitarQuantidade As Boolean, Optional nCodigoFilial As Integer) As Boolean
On Error GoTo skjdkdjs
Dim bRetorno As Boolean
Dim bAchouProduto As Boolean
Dim cStringSQL As String
Dim cStringSQL_BuscaEquivalencia As String
Dim cStringSQL_SelectPadrao As String
Dim cStringSQL_WherePadrao As String
Dim pProdutoSelecionadoBuscaRapida  As New Produto
Dim bBuscaPeloCodigo As Boolean
cStringSQLFixa_BuscaEquivalencia = "inner join itensgradeproduto_Busca_Extra igbe on ig.chaveunica=igbe.codigo_grade "
       
cStringSQL_SelectPadrao = "select cp.nome, cp.codigo CP_Codigo,cp.chaveunica CP_Chaveunica,ig.chaveunica IG_Chaveunica " & _
                    "from cadproduto cp inner join itensgradeproduto ig on ig.codigo=cp.chaveunica  "
                    

cStringSQL_WherePadrao = "where isnull(cp.ativado,0)=1  and cp.loja=" & nLojaLocalizacaoRapida
Dim bPodeProcurar As Boolean
For i = 1 To clListaCampos.Count
    cStringSQL = cStringSQL_SelectPadrao & IIf(Trim(UCase(clListaCampos(i))) = "IGBE.CODIGO", cStringSQLFixa_BuscaEquivalencia, "") & cStringSQL_WherePadrao
    
    If nIG_Chaveunica = 0 Then
       cStringSQL = cStringSQL & " and " & clListaCampos(i) & "='" & cTextoBusca & "'"
    Else
       cStringSQL = cStringSQL & " and IG.CHAVEUNICA=" & nIG_Chaveunica
    End If
    
    If UCase(clListaCampos(i)) = "CP.CODIGO" Then
       If Not Trim(cTextoBusca) Like String(Len(Trim(cTextoBusca)), "#") Or Len(Trim(cTextoBusca)) > 10 Then  'Limite do campo inteiro
          bPodeProcurar = False
       End If
    Else
       bPodeProcurar = True
    End If
    
    If bPodeProcurar Then
        Set rstTmpBuscaProduto = dDao.GerarResultSet(cStringSQL)
        If rstTmpBuscaProduto.RecordCount > 0 Then
           bAchouProduto = True
           If UCase(clListaCampos(i)) = "CP.CODIGO" Then
              bBuscaPeloCodigo = True
           End If
           i = clListaCampos.Count + 1
        End If
    End If
Next

If bAchouProduto Then
   bRetorno = SelecionaProduto(LocalizarItem(CStr(rstTmpBuscaProduto!CP_Codigo), nLojaLocalizacaoRapida, True), _
                    PreencheGridOpcoes(rstTmpBuscaProduto!CP_Chaveunica, nLojaLocalizacaoRapida, nTabelaPreco, True, True, rstTmpBuscaProduto!IG_ChaveUnica, nIDLinhaItens))

Else
   cMensagem = "PRODUTO NÃO LOCALIZADO"
End If

LocalizacaoRapidaProduto = bRetorno

Exit Function
skjdkdjs:
MsgBox Err.Description
Resume Next
End Function
Function LocalizarItem(cTextoBuscaProduto As String, nLoja As Integer, bExibirItemSemEstoque As Boolean) As ADODB.Recordset
On Error GoTo DKFJDKJ
Dim cStringSQL As String

cStringSQL = "select distinct (case when isnull(cp.TributaçãoIPI,0)=2 then cp.PercentualIPI else 0 end ) IPI ,cp.chaveunica,cp.codigo,cp.nome,cp.nomeimpresso,cp.percentualdeicms,cp.unidade,cp.UltimoPreco,cp.[TributaçãoIcms],cp.PermitirDesconto,cp.unidade,cp.localizacao, case when isnull(cp.PermitirDesconto,0)=1  and getdate()>cp.DescPermitidoDe and getdate() <=cp.DescPermitidoA then cp.DescPermitido else 0 end  DescPermitido ,cp.lote,isnull(cp.bloqueado,0) bloqueado, " & _
" cp.DescPermitidoDe,cp.DescPermitidoA  from Cadproduto cp " & _
" inner join itensgradeproduto ig on ig.codigo=cp.chaveunica " & _
" where isnull(cp.ativado,0)=1 and cp.loja=" & nLoja & _
IIf(Not bExibirItemSemEstoque, " and isnull(ig.estoqueinicial,0)>0", "") & _
IIf(Not cTextoBuscaProduto Like String(Len(Trim(cTextoBuscaProduto)), "#"), " and cp.nome like '" & cTextoBuscaProduto & "%'", " AND cp.codigo=" & cTextoBuscaProduto) & _
" order by cp.nome"


Set LocalizarItem = dDao.GerarResultSet(cStringSQL)

Exit Function
DKFJDKJ:
MsgBox Err.Description

End Function
Function PreencheGridOpcoes(nChaveunicaCadproduto As Long, nLoja As Integer, nTabelaDePreco As Integer, bExibirItemSemEstoque As Boolean, bReservaItem As Boolean, Optional nIG_Chaveunica As Long, Optional nIDNumeroItens As Long) As ADODB.Recordset
On Error GoTo kfjdkjfkd
Dim cStringSQL As String

cStringSQL = "select ig.chaveunica, ig.cor,ig.tamanho,ig.referencia,ig.codbarraint,ig.codbarraforn,ig.EstoqueInicial Estoque,itp.precovenda Venda " & _
            IIf(True, ", isnull((select isnull(sum(Quantidade),0) from vw_reserva_item vw_ri where vw_ri.codprod=ig.chaveunica " & IIf(nIDNumeroItens > 0, " and vw_ri.idunico<>" & nIDNumeroItens, "") & "),0) Reserva ", "") & _
            IIf(True, ", isnull(ig.estoqueinicial,0) - (select isnull(sum(Quantidade),0) Quantidade from vw_reserva_item vw_ri where vw_ri.codprod=ig.chaveunica " & IIf(nIDNumeroItens > 0, " and vw_ri.idunico<>" & nIDNumeroItens, "") & ") Disponivel ", ",ig.EstoqueInicial Disponivel") & _
            " from Itensgradeproduto ig " & _
            " Inner join ItensTabelaPreco itp on Itp.CodigoProduto=ig.chaveunica " & _
            " where " & IIf(Not bExibirItemSemEstoque, " isnull(ig.estoqueinicial,0)>0 and ", "") & IIf(nIG_Chaveunica = 0, " ig.codigo=" & nChaveunicaCadproduto, "ig.chaveunica=" & nIG_Chaveunica) & " and ig.Loja=" & nLoja & " and itp.Codigo=" & nTabelaDePreco & _
            " group by ig.chaveunica, ig.cor,ig.tamanho,ig.referencia,ig.EstoqueInicial ,ig.codbarraint,ig.codbarraforn,itp.precovenda "
            
Set PreencheGridOpcoes = dDao.GerarResultSet(cStringSQL)


Exit Function
kfjdkjfkd:
MsgBox Err.Description

End Function


Function SelecionaProduto(rstDetalhamentoItem As ADODB.Recordset, rstOpcoes As ADODB.Recordset) As Boolean
On Error GoTo skjdksjdk
Dim pProduto As New Produto
Dim nQtSelecionada As Currency

If rstDetalhamentoItem Is Nothing Then Exit Function

With rstDetalhamentoItem
     If .AbsolutePosition > 0 Then
         If IIf(IsNull(!bloqueado), False, !bloqueado) Then
            cMensagem = "PRODUTO BLOQUEADO PELO USUÁRIO"
            Exit Function
         End If
         
         Dim nQtEstoqueAtualFilial As Currency

         Set pProduto = New Produto
         With pProduto
            .CP_Chaveunica = rstDetalhamentoItem!chaveunica
            .CP_Codigo = rstDetalhamentoItem!Codigo
            .CP_descPermitido = IIf(IsNull(rstDetalhamentoItem!descpermitido), 0, rstDetalhamentoItem!descpermitido)
            .CP_PermitirDesconto = IIf(IsNull(rstDetalhamentoItem!PermitirDesconto), False, rstDetalhamentoItem!PermitirDesconto)
            .CP_Nome = IIf(IsNull(rstDetalhamentoItem!Nome), "", rstDetalhamentoItem!Nome)
            .CP_Nome_Impresso = IIf(IsNull(rstDetalhamentoItem!NomeImpresso), "", rstDetalhamentoItem!NomeImpresso)
            .CP_PercentualdeIcms = IIf(IsNull(rstDetalhamentoItem!PercentualdeIcms), 0, rstDetalhamentoItem!PercentualdeIcms)
            .CP_TributacaoIcms = IIf(IsNull(rstDetalhamentoItem!TributaçãoIcms), "1", rstDetalhamentoItem!TributaçãoIcms)
            .CP_UltimoPreco = IIf(IsNull(rstDetalhamentoItem!UltimoPreco), 0, rstDetalhamentoItem!UltimoPreco)
            .CP_unidade = IIf(IsNull(rstDetalhamentoItem!unidade), "UN", rstDetalhamentoItem!unidade)
            .IG_ChaveUnica = rstOpcoes!chaveunica
            .IG_CodTam = IIf(IsNull(rstOpcoes!Tamanho), "", rstOpcoes!Tamanho)
            .IG_NomeCor = IIf(IsNull(rstOpcoes!cor), "", rstOpcoes!cor)
            .IG_CodBarraForn = IIf(IsNull(rstOpcoes!codbarraforn), "", rstOpcoes!codbarraforn)
            .IG_CodBarraInt = IIf(IsNull(rstOpcoes!codbarraint), "", rstOpcoes!codbarraint)
            .IG_Referencia = IIf(IsNull(rstOpcoes!referencia), "", rstOpcoes!referencia)
            .IG_QuantidadeInformada = nQtSelecionada
            .CP_PercIPI = rstDetalhamentoItem!IPI
            .ITP_PrecoVenda = rstOpcoes!Venda
            
         End With

         Set pProdutoSelecionado = pProduto
         
         'clProdutosSelecionadosConsulta.Add pProduto
         
         
     End If
End With

SelecionaProduto = True

Exit Function
skjdksjdk:
MsgBox Err.Description
Resume Next

End Function


Function MontaListaCampos(nLojaMontaLista As Integer) As Collection
On Error GoTo dkjdkjfkd

Dim clCampos As New Collection
Dim vrLista As Variant

vrLista = Split(dDao.GerarResultSet("select isnull(SequenciaBusca,'codbarraint') SequenciaBusca from lojas where codigo=" & nLojaMontaLista)!SequenciaBusca, ";")

For i = 0 To UBound(vrLista)
   clCampos.Add vrLista(i)
Next

If clCampos.Count = 0 Then
  clListaCampos.Add "ig.codbarraint"
  clListaCampos.Add "ig.codbarraforn"
  clListaCampos.Add "ig.referencia"
End If

Set MontaListaCampos = clCampos

Exit Function
dkjdkjfkd:
MsgBox Err.Description
End Function

