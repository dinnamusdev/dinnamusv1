Attribute VB_Name = "ConsultarEst"

Public nUsuarioAtual As Double
Public nVendedorAtual As Double

Public clProdutosSelecionadosConsulta As New Collection

Public maCapQt As New Metodos_Aux.CapturaValores
Public clListaCampos As Collection
Public rstTmpBuscaProduto As ADODB.Recordset
Public pProdutoSelecionado As New Produto
Public cMensagem As String
Public clDadosEstoque As New Collection
Function InicializarGridQuantidade()
On Error GoTo sdskjdk

Dim rstGridQT As New ADODB.Recordset
Dim fldCampos As Fields

rstGridQT.Fields.Append "IG_Chaveunica", adBigInt, 8

rstGridQT.Fields.Append "Quatidade", adCurrency, 8

rstGridQT.Open , , adOpenStatic, adLockPessimistic

Exit Function
sdskjdk:
MsgBox Err.Description
End Function
Function LocalizarItem(cTextoBuscaProduto As String, nLoja As Integer, bExibirItemSemEstoque As Boolean, nFilial As Integer, Optional cAplicacao As String) As ADODB.Recordset
On Error GoTo DKFJDKJ
Dim cStringSQL As String

cStringSQL = "select distinct  cp.codigonbn, cp.finalidade, isnull(cp.bloquearnegativo,0) bloquearnegativo, (case when isnull(cp.TributaçãoIPI,0)=2 then cp.PercentualIPI else 0 end ) IPI ,cp.chaveunica,cp.codigo,cp.nome,cp.nomeimpresso,cp.percentualdeicms,cp.UltimoPreco,cp.[TributaçãoIcms],cp.PermitirDesconto,cp.unidade,cp.localizacao, case when isnull(cp.PermitirDesconto,0)=1  and getdate()>cp.DescPermitidoDe and getdate() <=cp.DescPermitidoA then cp.DescPermitido else 0 end  DescPermitido ,cp.lote,isnull(cp.bloqueado,0) bloqueado, " & _
" ISNULL(CP.ESTOQUEIDEAL,0) IDEAL,ISNULL(CP.MAXIMO,0) MAXIMO,ISNULL(CP.MINIMO,0) MINIMO, " & _
" cp.DescPermitidoDe,cp.DescPermitidoA  from Cadproduto cp " & _
" inner join itensgradeproduto ig on ig.codigo=cp.chaveunica " & _
IIf(Not bExibirItemSemEstoque, " inner join estoquefilial ef on ig.chaveunica =ef.CodigoProduto ", "") & _
" where isnull(cp.ativado,0)=1 and cp.loja=" & nLoja & _
IIf(Not bExibirItemSemEstoque, " and isnull(ef.estoque,0)>0 and ef.codigofilial=" & nFilial, "") & _
IIf(Replace(cTextoBuscaProduto, ",", "") Like Repli("[0-9]", Len(Replace(cTextoBuscaProduto, ",", ""))) And InStr(cTextoBuscaProduto, " ") = 0, " AND cp.codigo" & IIf(InStr(cTextoBuscaProduto, ",") > 0, " in (" & cTextoBuscaProduto & ")", "=" & cTextoBuscaProduto), " and cp.nome like '" & cTextoBuscaProduto & "%'") & _
IIf(Len(Trim(cAplicacao)) > 0, " and cp.finalidade like '%" & cAplicacao & "%'", "") & _
" order by cp.nome"

Set LocalizarItem = New ADODB.Recordset

'  LocalizarItem.Open cStringSQL, dDaoDinnamus.GetObjetoConexao, adOpenStatic, adLockOptimistic

Set LocalizarItem = dDaoDinnamus.GerarResultSet(cStringSQL)


Exit Function
DKFJDKJ:
MsgBox Err.Description

End Function


Function PreencheGridOpcoes(nChaveunicaCadproduto As Double, nLoja As Integer, nTabelaDePreco As Integer, bExibirItemSemEstoque As Boolean, bReservaItem As Boolean, Optional nIG_Chaveunica As Double, Optional nIDNumeroItens As Double, Optional nCodigoFilial) As ADODB.Recordset
On Error GoTo kfjdkjfkd
Dim cStringSQL As String

cStringSQL = "select ig.codicorprod,ig.chaveunica, ig.cor,ig.tamanho,ig.referencia,ig.codbarraint,ig.codbarraforn,(select top 1 ef.Estoque from estoquefilial ef where ef.codigoproduto=ig.chaveunica and ef.codigofilial=" & nCodigoFilial & ") Estoque,itp.precovenda Venda " & _
            IIf(True, ", isnull((select isnull(sum(Quantidade),0) from vw_reserva_item vw_ri where vw_ri.codprod=ig.chaveunica " & IIf(nIDNumeroItens > 0, " and vw_ri.idunico<>" & nIDNumeroItens, "") & "),0) Reserva ", "") & _
            IIf(True, ", isnull(ig.estoqueinicial,0) - (select isnull(sum(Quantidade),0) Quantidade from vw_reserva_item vw_ri where vw_ri.codprod=ig.chaveunica " & IIf(nIDNumeroItens > 0, " and vw_ri.idunico<>" & nIDNumeroItens, "") & ") Disponivel ", ",ig.EstoqueInicial Disponivel") & _
            " from Itensgradeproduto ig " & _
            " Inner join ItensTabelaPreco itp on Itp.CodigoProduto=ig.chaveunica " & _
            IIf(Not bExibirItemSemEstoque, " inner join estoquefilial ef on ig.chaveunica =ef.CodigoProduto ", "") & _
            " where " & IIf(Not bExibirItemSemEstoque, " isnull(ef.estoque,0)>0 and ef.codigofilial=" & nCodigoFilial & "  and ", "") & IIf(nIG_Chaveunica = 0, " ig.codigo=" & nChaveunicaCadproduto, "ig.chaveunica=" & nIG_Chaveunica) & " and ig.Loja=" & nLoja & " and itp.Codigo=" & nTabelaDePreco & _
            " group by ig.codicorprod,ig.chaveunica, ig.cor,ig.tamanho,ig.referencia,ig.EstoqueInicial ,ig.codbarraint,ig.codbarraforn,itp.precovenda  order by ig.cor,ig.tamanho "
            
Set PreencheGridOpcoes = dDaoDinnamus.GerarResultSet(cStringSQL)


Exit Function
kfjdkjfkd:
MsgBox Err.Description

End Function

Function Preenche_dbgDistibuicaoEstoque(nChaveUnicaItensgradeProduto As Double, nLoja As Integer) As ADODB.Recordset
On Error GoTo kfjskjdksj
Dim cStringSQL As String
Dim rstTmp As ADODB.Recordset

cStringSQL = "select f.CodigoFilial,f.NomeFilial,ef.Estoque from estoquefilial ef inner join Filial f " & _
             "on f.codigofilial=ef.Codigofilial where ef.CodigoProduto=" & nChaveUnicaItensgradeProduto & "  ORDER BY EF.CODIGOFILIAL"

Set rstTmp = dDaoDinnamus.GerarResultSet(cStringSQL)

Set Preenche_dbgDistibuicaoEstoque = rstTmp

Exit Function
kfjskjdksj:
MsgBox Err.Description
End Function


Function PreencheImagemProduto(nCodigo As Double, nLoja As Integer) As ADODB.Recordset
On Error GoTo dkjfdkjfk

Dim cStringSQL As String
Dim rstTmp As New ADODB.Recordset

cStringSQL = "select foto from cadproduto where codigo=" & nCodigo & " and loja=" & nLoja

rstTmp.CursorLocation = adUseClient
rstTmp.Open cStringSQL, dDaoDinnamus.GetObjetoConexao, adOpenStatic, adLockOptimistic

Set PreencheImagemProduto = rstTmp

Exit Function
dkjfdkjfk:
MsgBox Err.Description
End Function

Function PreencheGridReserva(nIDChaveUnica As Double) As ADODB.Recordset
On Error GoTo kjdskjdk
Dim cStringSQL As String
cStringSQL = "select * from vw_reserva_item where codprod=" & nIDChaveUnica & " order by codigo "

Set PreencheGridReserva = dDaoDinnamus.GerarResultSet(cStringSQL)

Exit Function
kjdskjdk:
MsgBox Err.Description
End Function

Function PreencheGridLote(nIDChaveUnica As Double) As ADODB.Recordset
On Error GoTo kjksjdksjk
Dim cStringSQL As String

cStringSQL = "select lt.IdLote,lt.DataValidade,lt.DataFabricacao, fb.nome Fabricante , iglp.qtUnidadeProduto from lotes lt " & _
             " inner join fabricante fb on lt.Fabricante=fb.codigo " & _
             " inner join itensgradeproduto_lotes iglp on iglp.idLote=lt.idLote where iglp.qtUnidadeProduto > 0 and iglp.idProduto=" & nIDChaveUnica & _
             " order by lt.DataValidade"

Set PreencheGridLote = dDaoDinnamus.GerarResultSet(cStringSQL)

Exit Function
kjksjdksjk:
MsgBox Err.Description
End Function

Function MontaListaCampos(nLojaMontaLista As Integer) As Collection
On Error GoTo dkjdkjfkd

Dim clCampos As New Collection
Dim vrLista As Variant

vrLista = Split(dDaoDinnamus.GerarResultSet("select isnull(SequenciaBusca,'codbarraint') SequenciaBusca from lojas where codigo=" & nLojaMontaLista)!SequenciaBusca, ";")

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

Private Function CapturarQuantidade(nTop As Double, nLeft As Double) As Currency
On Error GoTo kfjkjdk

Dim nQtInformada As Currency
Dim clRetorno As New Collection
If Not maCapQt.Iniciar("Quantidade do item", CDbl(nTop), CDbl(nLeft)) Then
   nQtInformada = 0
End If
If Not maCapQt.AddCampo("Informe a quantidade:", "", "", 1, eValor) Then
   nQtInformada = 0
End If

Set clRetorno = maCapQt.Exibir()
If clRetorno.Count > 0 Then
   nQtInformada = clRetorno(1)
End If

   

CapturarQuantidade = nQtInformada

Exit Function
kfjkjdk:
MsgBox Err.Description

End Function
Function EstoqueDaFilial(nCodigoProduto As Double, nCodigoFilial As Integer) As Currency
On Error GoTo kdjskjdk

Dim nQtEstoque As Currency

'MsgBox "select isnull(estoque,0) Estoque from estoquefilial where codigoproduto=" & nCodigoProduto & " and codigofilial=" & nCodigoFilial

If nCodigoFilial > 0 Then
   nQtEstoque = dDaoDinnamus.GerarResultSet("select isnull(estoque,0) Estoque from estoquefilial where codigoproduto=" & nCodigoProduto & " and codigofilial=" & nCodigoFilial).Fields("Estoque").Value
End If

EstoqueDaFilial = nQtEstoque



Exit Function
kdjskjdk:
MsgBox Err.Description, , "EstoqueDaFilial"
End Function
Function SelecionaProduto(rstDetalhamentoItem As ADODB.Recordset, rstOpcoes As ADODB.Recordset, rstLotes As ADODB.Recordset, rstLocalEstoque As ADODB.Recordset, bPermitirVendaSemEstoque As Boolean, Optional nQuantidadeEstoqueSolicitada As Currency, Optional bManterFormVisivel As Boolean, Optional bCapturarQuantidade As Boolean, Optional nTop As Double, Optional nLeft As Double, Optional nCodigoFilial As Integer) As Boolean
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
         Dim bProdBloqVendaNegativa As Boolean
         
         If Not BIgnorarVerificacaoProdutoEstoqueBloq Then
            bProdBloqVendaNegativa = IIf(IsNull(rstDetalhamentoItem.Fields("bloquearnegativo").Value), False, rstDetalhamentoItem.Fields("bloquearnegativo").Value)
         Else
            bProdBloqVendaNegativa = False
         End If
         
         nQtEstoqueAtualFilial = EstoqueDaFilial(rstOpcoes!CHAVEUNICA, nCodigoFilial)
          
     
         If Not DefineColecao_SituacaoEstoque(nQtEstoqueAtualFilial, IIf(IsNull(rstOpcoes!reserva), 0, rstOpcoes!reserva), nQtEstoqueAtualFilial - IIf(IsNull(rstOpcoes!reserva), 0, rstOpcoes!reserva)) Then Exit Function
         
         If bCapturarQuantidade Then
            nQtSelecionada = CapturarQuantidade(nTop, nLeft)
            If nQtSelecionada <= 0 Then
               cMensagem = "Informe uma quantidade Válida"
               Exit Function
            Else
               nQuantidadeEstoqueSolicitada = nQtSelecionada
            End If
         End If

         If Not bPermitirVendaSemEstoque Or bProdBloqVendaNegativa Then
            If nQuantidadeEstoqueSolicitada > nQtEstoqueAtualFilial Or nQtEstoqueAtualFilial <= 0 Then 'rstOpcoes!disponivel Then  'Or IIf(IsNull(rstOpcoes!disponivel), 0, rstOpcoes!disponivel) = 0 Then
               cMensagem = "ESTOQUE INSUFICIENTE " & vbCrLf & _
                          "===================" & vbCrLf & vbCrLf & _
                        "[" & rstDetalhamentoItem!Codigo & " - " & UCase(rstDetalhamentoItem!Nome) & "]" & vbCrLf & _
                        IIf(IsNull(rstOpcoes!cor), "", rstOpcoes!cor) & " " & IIf(IsNull(rstOpcoes!Tamanho), "", rstOpcoes!Tamanho) & vbCrLf & vbCrLf & _
                        "Estoque Atual: " & nQtEstoqueAtualFilial & vbCrLf & _
                        "Reservado    : " & IIf(IsNull(rstOpcoes!reserva), 0, rstOpcoes!reserva) & vbCrLf & _
                        "Disponível   : " & nQtEstoqueAtualFilial - IIf(IsNull(rstOpcoes!reserva), 0, rstOpcoes!reserva)
               Exit Function
            End If
         End If
         Set pProduto = New Produto
         With pProduto
            .CP_Chaveunica = rstDetalhamentoItem!CHAVEUNICA
            .CP_Codigo = rstDetalhamentoItem!Codigo
            .CP_descPermitido = IIf(IsNull(rstDetalhamentoItem!descpermitido), 0, rstDetalhamentoItem!descpermitido)
            .CP_PermitirDesconto = IIf(IsNull(rstDetalhamentoItem!PermitirDesconto), False, rstDetalhamentoItem!PermitirDesconto)
            .CP_Nome = IIf(IsNull(rstDetalhamentoItem!Nome), "", rstDetalhamentoItem!Nome)
            .CP_Nome_Impresso = IIf(IsNull(rstDetalhamentoItem!NomeImpresso), "", rstDetalhamentoItem!NomeImpresso)
            .CP_PercentualdeIcms = IIf(IsNull(rstDetalhamentoItem!PercentualdeIcms), 0, rstDetalhamentoItem!PercentualdeIcms)
            .CP_TributacaoIcms = IIf(IsNull(rstDetalhamentoItem!TributaçãoIcms), "1", rstDetalhamentoItem!TributaçãoIcms)
            .CP_UltimoPreco = IIf(IsNull(rstDetalhamentoItem!UltimoPreco), 0, rstDetalhamentoItem!UltimoPreco)
            .CP_unidade = IIf(IsNull(rstDetalhamentoItem!unidade), "UN", rstDetalhamentoItem!unidade)
            .IG_ChaveUnica = rstOpcoes!CHAVEUNICA
            .IG_CodTam = IIf(IsNull(rstOpcoes!Tamanho), "", rstOpcoes!Tamanho)
            .IG_NomeCor = IIf(IsNull(rstOpcoes!cor), "", rstOpcoes!cor)
            .IG_CodCor = IIf(IsNull(rstOpcoes!codicorprod), "", rstOpcoes!codicorprod)
            .IG_CodBarraForn = IIf(IsNull(rstOpcoes!codbarraforn), "", rstOpcoes!codbarraforn)
            .IG_CodBarraInt = IIf(IsNull(rstOpcoes!codbarraint), "", rstOpcoes!codbarraint)
            .IG_Referencia = IIf(IsNull(rstOpcoes!referencia), "", rstOpcoes!referencia)
            .IG_QuantidadeInformada = nQtSelecionada
            .CP_PercIPI = IIf(IsNull(rstDetalhamentoItem!IPI), 0, rstDetalhamentoItem!IPI)
            .CP_NCM = IIf(IsNull(rstDetalhamentoItem!CODIGONBN), 0, rstDetalhamentoItem!CODIGONBN)
            
            
            If Not rstLotes Is Nothing Then
               If rstLotes.AbsolutePosition > 0 Then
                 .IGL_idLote = rstLotes!idLote
               End If
            End If
            .ITP_PrecoVenda = rstOpcoes!Venda
            If rstLocalEstoque.RecordCount > 0 Then
                .EF_CodigoFilial = rstLocalEstoque!CodigoFilial
            Else
                .EF_CodigoFilial = 0
            End If
         End With

         Set pProdutoSelecionado = pProduto
         
         clProdutosSelecionadosConsulta.Add pProduto
         
         
     End If
End With

SelecionaProduto = True

Exit Function
skjdksjdk:
MsgBox Err.Description
Resume Next


End Function

Function LocalizarProdutoPadrao(cTextoBusca As String, nLojaLocalizacaoRapida As Integer, nTabelaPreco As Integer) As String
On Error GoTo skjdkdjs
Dim cRetornoBusca As String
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
    
    If nIG_Chaveunica = 0 Or IsEmpty(nIG_Chaveunica) Then
       
       cStringSQL = cStringSQL & " and " & clListaCampos(i) & "='" & cTextoBusca & "'"
    Else
       cStringSQL = cStringSQL & " and IG.CHAVEUNICA=" & nIG_Chaveunica
    End If
    
    If UCase(clListaCampos(i)) = "CP.CODIGO" Then
       If Not Trim(cTextoBusca) Like String(Len(Trim(cTextoBusca)), "#") Or Len(Trim(cTextoBusca)) > 8 Then  'Limite do campo inteiro
          bPodeProcurar = False
       Else
             bPodeProcurar = True
       End If
    Else
       bPodeProcurar = True
    End If
    
    If bPodeProcurar Then
        Set rstTmpBuscaProduto = dDaoDinnamus.GerarResultSet(cStringSQL)
        If rstTmpBuscaProduto.RecordCount > 0 Then
           rstTmpBuscaProduto.MoveFirst
           While Not rstTmpBuscaProduto.EOF
                 cRetornoBusca = cRetornoBusca & rstTmpBuscaProduto!CP_Codigo & IIf(rstTmpBuscaProduto.AbsolutePosition < rstTmpBuscaProduto.RecordCount, ",", "")
                 rstTmpBuscaProduto.MoveNext
           Wend
        
           bAchouProduto = True
           If UCase(clListaCampos(i)) = "CP.CODIGO" Then
              bBuscaPeloCodigo = True
           End If
           i = clListaCampos.Count + 1
        End If
    End If
Next

LocalizarProdutoPadrao = cRetornoBusca

Exit Function
skjdkdjs:
MsgBox Err.Description
End Function
Function LocalizacaoRapidaProduto(cTextoBusca As String, nLojaLocalizacaoRapida As Integer, bPermitirVendaSemEstoque As Boolean, nTabelaPreco As Integer, nIG_Chaveunica As Double, Optional nIDLinhaItens As Double, Optional nQtSolicitada As Currency, Optional bManterFormVisivel As Boolean, Optional bSolicitarQuantidade As Boolean, Optional nCodigoFilial As Integer, Optional nNaoExibirForm As Boolean) As Boolean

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
       
cStringSQL_SelectPadrao = "select cp.nome, cp.codigo CP_Codigo , CP.CODIGONBN ,cp.chaveunica CP_Chaveunica,ig.chaveunica IG_Chaveunica " & _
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
       If Not Trim(cTextoBusca) Like String(Len(Trim(cTextoBusca)), "#") Then ' Or Len(Trim(cTextoBusca)) > 8 Then  'Limite do campo inteiro
          bPodeProcurar = False
       Else
          bPodeProcurar = True
       End If
    Else
       bPodeProcurar = True
    End If
    
    If bPodeProcurar Then
        Debug.Print cStringSQL
        Set rstTmpBuscaProduto = dDaoDinnamus.GerarResultSet(cStringSQL)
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
   If bBuscaPeloCodigo And Not nNaoExibirForm And rstTmpBuscaProduto.RecordCount > 1 Then
      bRetorno = True
           cRetornoBusca = cTextoBusca
           'rstTmpBuscaProduto.MoveFirst
           'While Not rstTmpBuscaProduto.EOF
                ' cRetornoBusca = cRetornoBusca & rstTmpBuscaProduto!CP_Codigo & IIf(rstTmpBuscaProduto.AbsolutePosition < rstTmpBuscaProduto.RecordCount, ",", "")
                ' rstTmpBuscaProduto.MoveNext
          ' Wend
      
      
      AcionaFormConsulta nLojaLocalizacaoRapida, CStr(cRetornoBusca), bPermitirVendaSemEstoque, nTabelaPreco, bSolicitarQuantidade, bManterFormVisivel, nCodigoFilial
      
   Else
       bRetorno = SelecionaProduto(LocalizarItem(CStr(rstTmpBuscaProduto!CP_Codigo), nLojaLocalizacaoRapida, True, nCodigoFilial), _
                    PreencheGridOpcoes(rstTmpBuscaProduto!CP_Chaveunica, nLojaLocalizacaoRapida, nTabelaPreco, True, True, rstTmpBuscaProduto!IG_ChaveUnica, nIDLinhaItens, nCodigoFilial), _
                    PreencheGridLote(rstTmpBuscaProduto!IG_ChaveUnica), _
                    Preenche_dbgDistibuicaoEstoque(rstTmpBuscaProduto!IG_ChaveUnica, nLojaLocalizacaoRapida), bPermitirVendaSemEstoque, nQtSolicitada, False, False, , , nCodigoFilial)
   End If
Else
   cMensagem = "PRODUTO NÃO LOCALIZADO"
End If

LocalizacaoRapidaProduto = bRetorno

Exit Function
skjdkdjs:
MsgBox Err.Description
End Function
Function InicializaObjetos(nLoja As Integer) As Boolean
On Error GoTo skdjskjk

If clListaCampos Is Nothing Then
    Set clListaCampos = New Collection
End If
If clListaCampos.Count = 0 Then
   Set clListaCampos = MontaListaCampos(nLoja)
   Set rstTmpBuscaProduto = New ADODB.Recordset
End If

InicializaObjetos = True

Exit Function
skdjskjk:
MsgBox Err.Description

End Function
Function AcionaFormConsulta(nLojaConsultada As Integer, cTextoBusca As String, bVendaSemEstoque As Boolean, nTabelaDePreco As Integer, Optional bCapturarQuantidade As Boolean, Optional bManterFormVisivel As Boolean, Optional nCodigoFilial As Integer) As Boolean
On Error GoTo ksdjksj

frmConsultaEstoque.nLojas = nLojaConsultada
frmConsultaEstoque.nTabelaDePreco_FormOwner = nTabelaDePreco
frmConsultaEstoque.cTextoBusca = cTextoBusca
frmConsultaEstoque.bPermitirVendaSemEstoque = bVendaSemEstoque
frmConsultaEstoque.bManterFormVisivel = bManterFormVisivel
frmConsultaEstoque.bCapturarQuantidade = bCapturarQuantidade
frmConsultaEstoque.nCodigoFilial = nCodigoFilial
Set clProdutosSelecionadosConsulta = New Collection
frmConsultaEstoque.Show 1


Exit Function
ksdjksj:
MsgBox Err.Description
End Function

Private Function DefineColecao_SituacaoEstoque(nEstoqueFisico As Currency, nReserva As Currency, nDisponivel As Currency) As Boolean
On Error GoTo dashdaj

Set clDadosEstoque = New Collection
clDadosEstoque.Add nEstoqueFisico, "Fisico"
clDadosEstoque.Add nReserva, "Reserva"
clDadosEstoque.Add nDisponivel, "Disponivel"

DefineColecao_SituacaoEstoque = True

Exit Function
dashdaj:
MsgBox Err.Description

End Function

