Attribute VB_Name = "Estoque"
Public faFuncoesExtras As New FUNCOES_EXTRAS.MetodosDeNegocio
Public Function FuncoesExtra_Mensagem() As String
On Error GoTo DKFJDK


FuncoesExtra_Mensagem = faFuncoesExtras.Msg

Exit Function
DKFJDK:
MsgBox Err.Description
    
End Function

Public Function FuncoesExtras_LocalizarProdutoRapida(nLoja As Integer, nTabelaDePreco As Integer, cTextoBusca As String, nCodigoFilial As Integer, Optional bVendaSemEstoque As Boolean) As Produto
On Error GoTo DKFJDK

Dim pProdutoRetorno As New Produto

If nTabelaDePreco = -0 Then
   nTabelaDePreco = RetornaCodigoTabelaDePreco(Nothing)
End If


Set pProdutoRetorno = faFuncoesExtras.ConsultarProdutosSemForm(nLoja, cTextoBusca, bVendaSemEstoque, nTabelaDePreco, , , , nCodigoFilial, False)


Set FuncoesExtras_LocalizarProdutoRapida = pProdutoRetorno

Exit Function
DKFJDK:
MsgBox Err.Description
End Function

Public Function FuncoesExtras_LocalizarProduto(nLoja As Integer, nTabelaDePreco As Integer, cTextoBusca As String, Optional dDaoConexao As DAO_DinnamuS.conexao, Optional bExibirFormPesquisa As Boolean) As Produto
On Error GoTo DKFJDK

Dim pProdutoRetorno As New Produto
If nTabelaDePreco = -0 Then
   nTabelaDePreco = RetornaCodigoTabelaDePreco(dDaoConexao.GetObjetoConexao)
End If

If Not bExibirFormPesquisa Then

    Set pProdutoRetorno = faFuncoesExtras.ConsultarProdutosSemForm(nLoja, cTextoBusca, True, nTabelaDePreco, , , , RetornaCodigoFilialPadrao(RetornaCodigoLojaMatriz), True)
Else
   Set pProdutoRetorno = faFuncoesExtras.ConsultarProdutos(nLoja, cTextoBusca, True, nTabelaDePreco, , , , RetornaCodigoFilialPadrao(RetornaCodigoLojaMatriz), , , True)
End If



 
Set FuncoesExtras_LocalizarProduto = pProdutoRetorno


Exit Function
DKFJDK:
MsgBox Err.Description
End Function
Public Function FuncoesExtras_LocalizarListaProduto(nLoja As Integer, nTabelaDePreco As Integer, cTextoBusca As String, nCodigoFilial As Integer, Optional bNaoCapturarQt As Boolean) As Collection
On Error GoTo DKFJDK

Dim clpProdutoRetorno As New Collection
Dim pProdutoRetorno As New Produto

Set clpProdutoRetorno = faFuncoesExtras.ConsultarListaProdutos(nLoja, cTextoBusca, True, nTabelaDePreco, , , , Not bNaoCapturarQt, True, nCodigoFilial)

Set FuncoesExtras_LocalizarListaProduto = clpProdutoRetorno

Exit Function
DKFJDK:
MsgBox Err.Description
End Function
Public Function FuncoesExtras_LocalizarListaProduto_ValidandoEstoque(nLoja As Integer, nTabelaDePreco As Integer, cTextoBusca As String, nCodigoFilial As Integer, Optional bNaoCapturarQt As Boolean, Optional bVendaSemEstoque As Boolean) As Collection
On Error GoTo DKFJDK

Dim clpProdutoRetorno As New Collection
Dim pProdutoRetorno As New Produto

Set clpProdutoRetorno = faFuncoesExtras.ConsultarListaProdutos(nLoja, cTextoBusca, bVendaSemEstoque, nTabelaDePreco, , , , Not bNaoCapturarQt, True, nCodigoFilial)

Set FuncoesExtras_LocalizarListaProduto_ValidandoEstoque = clpProdutoRetorno

Exit Function
DKFJDK:
MsgBox Err.Description
End Function


Function Atendimento_RetornaNomeMovimentacao(nCodigoMov As Integer) As Variant
On Error GoTo DKFJDKJ

Dim cStringSQL As String

cStringSQL = "select tipo + '_' + descricao as mov from tipomovestoque where codigo=" & nCodigoMov

Atendimento_RetornaNomeMovimentacao = Split(cnConexaoUniversal.Execute(cStringSQL)!mov, "_")

Exit Function
DKFJDKJ:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_RetornaNomeMovimentacao", vbInformation
 

End Function
Function Atendimento_VerificarMovimentacao_SQL(tmeTipoMovimentacaoEstoque As clTipoMovimentacaoEstoque) As clTipoMovimentacaoEstoque
Dim cStringSQL As String
 
cStringSQL = "select 1 from tipomovEstoque where codigo=" & tmeTipoMovimentacaoEstoque.codigo & " and descricao='" & tmeTipoMovimentacaoEstoque.Nome & "' and tipo='" & tmeTipoMovimentacaoEstoque.tipo & "'"
If cnConexaoUniversal.Execute(cStringSQL).RecordCount = 0 Then
   tmeTipoMovimentacaoEstoque.codigo = 0
End If
Set Atendimento_VerificarMovimentacao_SQL = tmeTipoMovimentacaoEstoque

Exit Function
DKFJDKJ:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_VerificarMovimentacao_SQL", vbInformation
 


End Function
Function RetornaPrecoVenda2(nChaveunica As Currency, Optional cNomeTabelaPreco As String) As Currency
On Error GoTo sdjskdjsk
 
 
 Dim rst_preco As New ADODB.Recordset
 Dim conXXX As New ADODB.Connection
 Dim cStringSQL  As String
 
 
 cStringSQL = "SELECT     itensgradeproduto.precovenda FROM         Itenstabelapreco INNER JOIN " & _
              "Tabeladepreco ON Tabeladepreco.chaveunica = Itenstabelapreco.Codigo INNER JOIN " & _
              "itensgradeproduto ON Itenstabelapreco.Codigoproduto = itensgradeproduto.chaveunica INNER JOIN " & _
              "cadproduto ON itensgradeproduto.codigo = cadproduto.chaveunica " & _
              "Where cadproduto.codigo=" & nChaveunica & " and tabeladepreco.descricao='" & cNomeTabelaPreco & "'"

conXXX.Open "FILE NAME=cnxdinnamus.cnx"
Set rst_preco = ExecutaSQLRetornaRecordset2(cStringSQL, conXXX)
 With rst_preco
      If .RecordCount > 0 Then
         RetornaPrecoVenda2 = IIf(IsNull(!precovenda) = True, 0, !precovenda)
      Else
        RetornaPrecoVenda2 = 0
      End If
 End With
conXXX.Close
Exit Function
sdjskdjsk:
MsgBox Err.Description
Resume Next
End Function

Function ExecutaSQLRetornaRecordset2(cString As String, cnConnection As ADODB.Connection) As ADODB.Recordset
On Error GoTo sdkjsdksjk

Dim tmp_recordset As New ADODB.Recordset

tmp_recordset.CursorLocation = adUseClient
tmp_recordset.Open cString, cnConnection, adOpenDynamic, adLockPessimistic


Set ExecutaSQLRetornaRecordset2 = tmp_recordset



Exit Function
sdkjsdksjk:
MsgBox Err.Description
Resume Next
End Function

Function Atendimento_BaixaEstoque(nCodigoProduto As Double, nEstoque As Currency, cTipoMovimentacao As String) As Boolean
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
Function Atendimento_EstoqueAtual(nCodigoProduto As Double, nFilial As Integer, nLoja As Integer) As Currency
On Error GoTo sdhsdhsj

Dim cStringSQL As String
Dim nEstoqueAtual As Currency
Dim nNovoEstoque As Currency
Dim tmp_recordset As ADODB.Recordset

cStringSQL = "select isnull(estoque,0) estoque from EstoqueFilial where CodigoProduto=" & nCodigoProduto & " and CodigoFilial=" & nFilial & " and CodigoLoja=" & nLoja
'Debug.Print cStringSQL
Set tmp_recordset = cnConexaoUniversal.Execute(cStringSQL)
If tmp_recordset.RecordCount > 0 Then
    With tmp_recordset
       nEstoque = .Fields("estoque").Value
    End With
    
End If

Atendimento_EstoqueAtual = nEstoque

Exit Function
sdhsdhsj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_EstoqueAtual", vbInformation

End Function

Function Atendimento_BaixaEstoque_Filial(nCodigoProduto As Double, nEstoque As Currency, cTipoMovimentacao As String, nFilial As Integer, nLoja As Integer) As Boolean
On Error GoTo sdhsdhsj

Dim cStringSQL As String
Dim nEstoqueAtual As Currency
Dim nNovoEstoque As Currency
Dim tmp_recordset As ADODB.Recordset

cStringSQL = "select estoque from EstoqueFilial where CodigoProduto=" & nCodigoProduto & " and CodigoFilial=" & nFilial & " and CodigoLoja=" & nLoja
'Debug.Print cStringSQL
Set tmp_recordset = cnConexaoUniversal.Execute(cStringSQL)
If tmp_recordset.RecordCount > 0 Then
    With tmp_recordset
    
        If IsNull(!estoque) Then
            nNovoEstoque = nEstoque * IIf(cTipoMovimentacao = "S", -1, 1)
        Else
            If cTipoMovimentacao = "S" Then
               nNovoEstoque = !estoque - nEstoque
            Else
               nNovoEstoque = !estoque + nEstoque
            End If
        End If
    End With
    
    cStringSQL = "update EstoqueFilial set estoque =" & Replace(CStr(nNovoEstoque), ",", ".") & " where CodigoProduto=" & nCodigoProduto & " and CodigoFilial=" & nFilial & " and CodigoLoja=" & nLoja
    
    cnConexaoUniversal.Execute cStringSQL
End If

Atendimento_BaixaEstoque_Filial = True

Exit Function
sdhsdhsj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_BaixaEstoque_Filial", vbInformation
 
End Function
Public Function VerificarExistemProdutos_ComTrocadosNormal(nCodigoVenda As Double) As Boolean
On Error GoTo dksdksjk

If cnConexaoUniversal.Execute("select 1 from itensdevolvidos id " & _
                              "where   CodigoUsuarioAutorizouTroca is null and id.codigo=" & nCodigoVenda & " and ltrim(rtrim(id.nomemov))='NORMAL'").RecordCount > 0 Then
    VerificarExistemProdutos_ComTrocadosNormal = True
End If
     
Exit Function
dksdksjk:
MsgBox Err.Description
       
End Function
Public Function VerificarExistemProdutos_ComTrocadosComDefeito(nCodigoVenda As Double) As Boolean
On Error GoTo dksdksjk

If cnConexaoUniversal.Execute("select 1 from itensdevolvidos id " & _
                              "where  CodigoUsuarioAutorizouTroca is null and  id.codigo=" & nCodigoVenda & " and ltrim(rtrim(id.nomemov))='DEFEITO'").RecordCount > 0 Then
    VerificarExistemProdutos_ComTrocadosComDefeito = True
End If
     
Exit Function
dksdksjk:
MsgBox Err.Description
       
End Function
Public Function BaixaEstoque(cParametroAntigo As String, rstItemsABaixar As ADODB.Recordset, nCodigoVenda As Double, nCodigoMovimentacao As Integer, cNomeMovimentacao As String, cTipoMovimentacao As String, nLoja As Integer, Optional bTransferencia As Boolean, Optional nCodigoMov As Double, Optional nTipo As Integer, Optional nFilial As Integer, Optional bTroca As Boolean, Optional NaoEEncomenda As Boolean, Optional nCodigoRevendedor As Double, Optional nCodigoProcessamentoRevenda As Double, Optional nCodigoRevenda As Double) As Boolean
On Error GoTo Erro
'nTipo=0 - Venda
'nTipo=1 - Transferencia
'nTipo=2 - Compra
Dim bInserirItens As Boolean
Dim nCodigoProduto As Double
Dim nQuantidade As Currency

Dim nCodigoMovSaidaTrocaProdutoComDefeito As Double
If bTransferencia Then nTipo = 1

If nCodigoMov = 0 Then
   nCodigoMov = Atendimento_CriaDetalheMovimentacao(nCodigoMovimentacao, nCodigoVenda, nLoja, bTransferencia, nTipo, nFilial, nCodigoRevendedor, nCodigoProcessamentoRevenda)
   bInserirItens = True
   If bTroca Then
     If VerificarExistemProdutos_ComTrocadosComDefeito(nCodigoVenda) Then
        
        Dim tmeTipoMov As New clTipoMovimentacaoEstoque
        With tmeTipoMov
            .codigo = 4
            .Nome = "Ajusta de Saida"
            .tipo = "S"
        End With
        If Atendimento_VerificarMovimentacao_SQL(tmeTipoMov).codigo <> tmeTipoMov.codigo Then
           MsgBox "A movimentação de estoque :" & vbCrLf & vbCrLf & "(4) - Ajuste de Saída - (Saida)" & vbCrLf & vbCrLf & _
           "Não foi localizada na tabela de movimentação de estoque" & vbCrLf & "Corrija o problema e tente novamente", vbInformation, "Venda"
           Exit Function
        End If
        nCodigoMovSaidaTrocaProdutoComDefeito = Atendimento_CriaDetalheMovimentacao(4, nCodigoVenda, nLoja, bTransferencia, nTipo, nFilial)
     End If
   End If
End If


If nCodigoMov = 0 Then Exit Function
Dim nIDLote As String
Dim bProcessarEstoqueItem As Boolean
With rstItemsABaixar
    If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
            If nTipo = 0 Then
                If Not NaoEEncomenda Then
                    If IsNull(.Fields("situacaoencomenda").Value) Then
                       bProcessarEstoqueItem = True
                    Else
                        If .Fields("situacaoencomenda") = "ENTREGA" And IsNull(.Fields("estoqueOk")) Then
                           bProcessarEstoqueItem = True
                        Else
                           bProcessarEstoqueItem = False
                        End If
                    End If
                Else
                    bProcessarEstoqueItem = True
                End If
            Else
                bProcessarEstoqueItem = True
            End If
            If bProcessarEstoqueItem Then
                Dim nQtCodMov As Currency
                
                'If Not IsNull(!codmov) Then
                '   If IsNumeric(!codmov) Then
                '      nQtCodMov = CCur(!codmov)
                '   End If
                'End If
                nCodigoProduto = !codprod
                
                nQuantidade = !Quantidade '- nQtCodMov
                
                If bInserirItens Then
                    
                   If cnConexaoUniversal.Execute("select 1  from sysobjects so inner join syscolumns sc on so.id=sc.id where so.name='itensmovtrans' and so.xtype='U' and sc.name='idLote'").RecordCount > 0 Then
                      nIDLote = IIf(Not IsNull(BuscarCampoNoRstSemMSGError(rstItemsABaixar, "idLote")), BuscarCampoNoRstSemMSGError(rstItemsABaixar, "idLote"), "")
                   End If
                   Dim cCodigoRevenda As String
                   Dim cPreco As String, cTotal As String
                   
                   cCodigoRevenda = BuscarCampoNoRstSemMSGError(rstItemsABaixar, "codigorevenda")
                   
                   If cCodigoRevenda = "" Then
                       cCodigoRevenda = "0"
                   End If
                   
                   cTotal = BuscarCampoNoRstSemMSGError(rstItemsABaixar, "total")
                   If cTotal = "" Then
                      cTotal = "0"
                   End If
                   
                   cPreco = BuscarCampoNoRstSemMSGError(rstItemsABaixar, "preco")
                   If cPreco = "" Then
                      cPreco = "0"
                   End If
                   
                   
                   If Not Atendimento_RegistraItensMovEstoque(nCodigoMov, nCodigoProduto, CStr(nCodigoMovimentacao), cNomeMovimentacao, cTipoMovimentacao, Date, nQuantidade, nLoja, nIDLote, CDbl(cCodigoRevenda), CDbl(cPreco), CDbl(cTotal), nFilial) Then
                      Exit Function
                   End If
                   If bTroca Then
                      If nCodigoMovSaidaTrocaProdutoComDefeito > 0 Then
                         If UCase(Trim(IIf(IsNull(!nomemov), "", !nomemov))) = "DEFEITO" Then
                            If Not Atendimento_RegistraItensMovEstoque(nCodigoMovSaidaTrocaProdutoComDefeito, nCodigoProduto, "4", "Ajuste de Saída", "S", Date, nQuantidade, nLoja, nIDLote) Then
                               Exit Function
                            End If
                         End If
                      End If
                   End If
                Else
                    cnConexaoUniversal.Execute "update itensmovestoque set estoqueanterior =" & FormatarNumeroQuery(Atendimento_EstoqueAtual(.Fields("codprod").Value, nFilial, nLoja)) & " where CHAVEUNICA = " & .Fields("CHAVEUNICA").Value
                End If
                
                
                If Not Atendimento_BaixaEstoque(nCodigoProduto, nQuantidade, cTipoMovimentacao) Then
                   Exit Function
                End If
                 
                
                
                'if cnConexaoUniversal.Execute("select
                
                nLoja = cnConexaoUniversal.Execute("select codigoloja from filial where codigofilial=" & nFilial).Fields("codigoloja").Value
                 
                If Not Atendimento_BaixaEstoque_Filial(nCodigoProduto, nQuantidade, cTipoMovimentacao, nFilial, nLoja) Then Exit Function
                
                If bTroca Then
                   If nCodigoMovSaidaTrocaProdutoComDefeito > 0 Then
                      If UCase(Trim(IIf(IsNull(!nomemov), "", !nomemov))) = "DEFEITO" Then
                         If Not Atendimento_BaixaEstoque(nCodigoProduto, nQuantidade, "S") Then
                            Exit Function
                         End If
                         If nFilial > 0 Then
                            If Not Atendimento_BaixaEstoque_Filial(nCodigoProduto, nQuantidade, "S", nFilial, nLoja) Then Exit Function
                         End If
                      End If
                   End If
                End If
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
MsgBox "Nao foi possivel realizar a movimentação de Estoque ." & vbCrLf & vbCrLf & Err.Description, vbCritical, "Automação DinnamuS"
 
End Function
Function Atendimento_MovimentaEstoque_BaixaEstoqueLote(rstItens As ADODB.Recordset) As Boolean
On Error GoTo dsdjsj
With rstItens
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                    If Not IsNull(!idLote) Then
                       If Not Atendimento_MovimentaEstoque_LoteProduto(!codprod, !idLote, !Quantidade, "-") Then Exit Function
                    End If
                    .MoveNext
        Wend
     End If
End With

Atendimento_MovimentaEstoque_BaixaEstoqueLote = True

Exit Function
dsdjsj:
MsgBox Err.Description
End Function


Function Atendimento_MovimentaEstoque_LoteProduto(nIdProduto As Double, cIdLote As String, nQuantidade As Currency, cTipo As String) As Boolean
On Error GoTo dsdjsj

cnConexaoUniversal.Execute "update itensgradeproduto_lotes set qtUnidadeProduto=qtUnidadeProduto " & cTipo & Replace(CStr(nQuantidade), ",", ".") & " where idProduto=" & nIdProduto & " and idLote='" & cIdLote & "'"

Atendimento_MovimentaEstoque_LoteProduto = True

Exit Function
dsdjsj:
MsgBox Err.Description
End Function
Public Function Atendimento_RegistraItensMovEstoque(nCodigoMovimentacao As Double, nCodigoProduto As Double, cCodMov As String, cNomeMovimentacao As String, cTipoMov As String, dData As Date, nQuantidade As Currency, nLoja As Integer, Optional cIdLote As String, Optional nCodigoRevenda As Double, Optional nPreco As Currency, Optional nTotal As Currency, Optional nFilial As Integer) As Boolean
On Error GoTo dkjfdkjfkd

Dim cStringSQL As String
Dim EstoqueAnterior As Currency

Dim EstoqueAtual As Currency

EstoqueAnterior = Atendimento_EstoqueAtual(nCodigoProduto, nFilial, nLoja)

 
  
 cStringSQL = "insert into ItensMovEstoque (estoqueatual,estoqueanterior,preco,total,CODIGOREVENDA,CHAVEUNICA,codigo,codprod,codmov,nomemov,tipomov,data,quantidade,loja" & IIf(Len(Trim(cIdLote)) > 0, ",idLote", "") & _
             ") values (" & FormatarNumeroQuery(EstoqueAnterior) & "," & FormatarNumeroQuery(EstoqueAnterior) & "," & FormatarNumeroQuery(nPreco) & "," & FormatarNumeroQuery(nTotal) & "," & nCodigoRevenda & "," & GerarNovoCodigoTabela(cnConexaoUniversal.ConnectionString, "itensmovestoque") & ", " & _
             nCodigoMovimentacao & "," & nCodigoProduto & ",'" & cCodMov & "','" & cNomeMovimentacao & "','" & cTipoMov & "'," & _
             "'" & Format(dData, "mm/dd/yy") & "'," & Replace(nQuantidade, ",", ".") & "," & nLoja & IIf(Len(Trim(cIdLote)) > 0, ",'" & cIdLote & "'", "") & ")"

cnConexaoUniversal.Execute cStringSQL

Atendimento_RegistraItensMovEstoque = True


Exit Function
dkjfdkjfkd:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_ItensMovEstoque", vbInformation

End Function


Public Function Atendimento_CriaDetalheMovimentacao(nCodigoMovimentacao As Integer, nCodigoTransferencias As Double, nLojaRec As Integer, Optional bTransferencia As Boolean, Optional nTipo As Integer, Optional nFilial As Integer, Optional nCodigoRevendedor As Double, Optional nCodigoProcessamentoRevenda As Double) As Double
On Error GoTo dfkdjfkdj
Dim nCodigoMovimentacaoRetorno As Double
Dim cStringSQL As String
Dim cCampoIdMov As String
   
'Cria a detalhe da movimentação
aRetonoDadosTipoMov = Atendimento_RetornaNomeMovimentacao(nCodigoMovimentacao)
If nTipo = 0 Then 'Venda
    cCampoIdMov = "codigovenda"
ElseIf nTipo = 1 Then 'Transferencia
        cCampoIdMov = "codigotransferencia"
ElseIf nTipo = 2 Then 'Compra
            cCampoIdMov = "numerocompra"
ElseIf nTipo = 3 Then 'Inventario
        cCampoIdMov = "codigoinventario"
ElseIf nTipo = 4 Then 'Inventario
        cCampoIdMov = "codigotmp"
End If

cStringSQL = "insert into dadosmoviestoque (codigo,feito,codmov,tipomov,nomemov,loja,data," & cCampoIdMov & IIf(nFilial > 0, ",codigofilial", "") & " ,codigorevendedor,codigo_processamento_revenda ) " & _
                  "values (" & GerarNovoCodigoTabela(cnConexaoUniversal.ConnectionString, "dadosmoviestoque") & ",'S'," & nCodigoMovimentacao & ",'" & aRetonoDadosTipoMov(0) & "','" & aRetonoDadosTipoMov(1) & _
                  "'," & nLojaRec & ",'" & Format(Date, "mm/dd/yy") & "'," & nCodigoTransferencias & IIf(nFilial > 0, "," & nFilial, "") & "," & nCodigoRevendedor & "," & nCodigoProcessamentoRevenda & ")"

cnConexaoUniversal.Execute cStringSQL

cStringSQL = "select top 1 codigo from dadosmoviestoque where " & cCampoIdMov & "=" & nCodigoTransferencias & " and codmov=" & nCodigoMovimentacao & " order by codigo desc"

Atendimento_CriaDetalheMovimentacao = cnConexaoUniversal.Execute(cStringSQL)!codigo


Exit Function
dfkdjfkdj:

MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_CriaDetalheMovimentacao", vbInformation
 
End Function



Public Function ExistemProdutosCambioNota(nCodigo As Double) As Boolean
On Error GoTo sdjshdjhsj

Dim bRetorno As Boolean

AbrirConexaoUniversal True

ExistemProdutosCambioNota = ExistemProdutosCambioNota_SQL(nCodigo)

FechaConexaoUniversal , True
 
Exit Function
sdjshdjhsj:
MsgBox Err.Description
End Function

Public Function ExistemProdutosCambioNota_SQL(nCodigo As Double) As Boolean
On Error GoTo sdjshdjhsj

If cnConexaoUniversal.Execute("select * from itensorc io " & _
                           "inner join itensgradeproduto ig " & _
                           "on ig.chaveunica=io.codprod " & _
                           "inner join cadproduto cp " & _
                           "on cp.chaveunica=ig.codigo " & _
                           "where isnull(cp.cambio,0)<>1 and isnull(io.total,0) <=0 and io.codigo=" & nCodigo).RecordCount > 0 Then
    ExistemProdutosCambioNota_SQL = True
End If


Exit Function

sdjshdjhsj:
MsgBox Err.Description
End Function

Public Function ProdutoCambio(nCodigoProduto As Double) As Boolean
On Error GoTo ksdjksjdk

AbrirConexaoUniversal True

ProdutoCambio = ProdutoCambio_SQL(nCodigoProduto)

FechaConexaoUniversal , True



Exit Function
ksdjksjdk:
MsgBox Err.Description
End Function
Private Function ProdutoCambio_SQL(nCodigoProduto As Double) As Boolean
On Error GoTo ksdjksjdk


If cnConexaoUniversal.Execute("select 1 from cadproduto cp inner join itensgradeproduto ig  on cp.chaveunica=ig.codigo where isnull(cp.cambio,0)=1 and ig.chaveunica=" & nCodigoProduto).RecordCount > 0 Then
   ProdutoCambio_SQL = True
End If


Exit Function
ksdjksjdk:
MsgBox Err.Description
End Function


Public Function ProdutoCambioNotaVenda_SQL(nCodigo As Double) As Boolean
On Error GoTo sdjshdjhsj

If cnConexaoUniversal.Execute("select * from itensorc io " & _
                           "inner join itensgradeproduto ig " & _
                           "on ig.chaveunica=io.codprod " & _
                           "inner join cadproduto cp " & _
                           "on cp.chaveunica=ig.codigo " & _
                           "where isnull(cp.cambio,0)=1 and isnull(io.total,0) < 0 and io.codigo=" & nCodigo).RecordCount > 0 Then
    ProdutoCambioNotaVenda_SQL = True
End If


Exit Function

sdjshdjhsj:
MsgBox Err.Description
End Function


Public Function ListarConferentes() As ADODB.Recordset
On Error GoTo kdfjdkj

Set ListarConferentes = dDaoDinnamusGeral.GerarResultSet( _
"select distinct u.codigo,u.nome " & _
"    from usuario u " & _
"        inner join acessousuario au " & _
"            on au.codusuario=u.codigo " & _
"    where nomeopcao='Conferente' and au.acesso='S'")


Exit Function
kdfjdkj:
MsgBox Err.Description
End Function
Public Function ListarEntregador() As ADODB.Recordset
On Error GoTo kdfjdkj

Set ListarEntregador = dDaoDinnamusGeral.GerarResultSet( _
"select distinct u.codigo,u.nome " & _
"    from usuario u " & _
"        inner join acessousuario au " & _
"            on au.codusuario=u.codigo " & _
"    where nomeopcao='Entregador' and au.acesso='S'")

Exit Function
kdfjdkj:
MsgBox Err.Description
End Function

Public Function ListarRespEntrega(nCodigoUsuarioRespEntrega As Integer) As ADODB.Recordset
On Error GoTo kdfjdkj


Set ListarRespEntrega = dDaoDinnamusGeral.GerarResultSet( _
"select distinct u.codigo,u.nome " & _
"    from usuario u " & _
"        inner join acessousuario au " & _
"            on au.codusuario=u.codigo " & _
"    where nomeopcao='RespSetorEntrega' and au.acesso='S' " & IIf(nCodigoUsuarioRespEntrega > 0, "and u.codigo=" & nCodigoUsuarioRespEntrega, ""))



Exit Function
kdfjdkj:
MsgBox Err.Description
End Function



Public Function ProcessarEntrega(nCodigoOrcEntregue As Double, nCodigoResp As Integer, nCodigoConf As Integer, nCodigoEntregador As Integer)
On Error GoTo KFJDKJ



ProcessarEntrega = dDaoDinnamusGeral.ExecutaSQL("update dadosorc set setorEntrega_conf=" & nCodigoConf & ",setorEntrega_resp=" & nCodigoResp & ",setorEntrega_Entregador=" & nCodigoEntregador & ",SetorEntrega_DataHoraEntrega='" & Format(Date, "yyyy-mm-dd") & " " & Format(Time, "hh:mm:ss") & "' where codigo=" & nCodigoOrcEntregue)


Exit Function
KFJDKJ:
MsgBox Err.Description
End Function


Function RetornaNomeCliente(nCodigo) As String
On Error GoTo kfdjdkfjk
Dim ddaoDinnamus As New DAO_DinnamuS.conexao
Dim rstDadosCliente As ADODB.Recordset

ddaoDinnamus.AbrirConexaoUniversal True

Set rstDadosCliente = ddaoDinnamus.GerarResultSet("select nome from clientes where codigo=" & nCodigo & " and LOJA in (" & RetornarCodigoLojasDaRede(Form1.lojaAtual.Recordset!codigo, Form1.lojaAtual.ConnectionString) & ")")

If rstDadosCliente.RecordCount > 0 Then
   RetornaNomeCliente = rstDadosCliente!Nome
End If

ddaoDinnamus.FechaConexaoUniversal , True

Exit Function
kfdjdkfjk:
MsgBox Err.Description

End Function


Function RetornaClientePadrao() As Collection
On Error GoTo kfdjdkfjk

Dim rstDadosCliente As ADODB.Recordset
Dim clDados As New Collection
Dim nLojas As Integer
nLojas = Form1.lojaAtual.Recordset!codigo


Set rstDadosCliente = dDaoDinnamusGeral.GerarResultSet("select c.codigo,c.nome " & _
                                                        " from clientes c " & _
                                                        "    inner join lojas l " & _
                                                        "        on l.codigo=c.loja " & _
                                                        " where l.clientepadrao=c.codigo  and l.codigo=" & nLojas)

If rstDadosCliente.RecordCount > 0 Then
    With clDados
        .Add CStr(rstDadosCliente!codigo), "Codigo"
        .Add CStr(IIf(IsNull(rstDadosCliente!Nome), "**CONSUMIDOR**", rstDadosCliente!Nome)), "Nome"
    End With
Else
        clDados.Add "0", "Codigo"
        clDados.Add "** Consumidor **", "Nome"

End If

Set RetornaClientePadrao = clDados

Exit Function
kfdjdkfjk:
MsgBox Err.Description

End Function

Function VerificarTabelaFilial(ddaoDinnamus As DAO_DinnamuS.conexao) As Boolean
On Error GoTo kjskjd


If ddaoDinnamus.GerarResultSet("select count(*) Tabela from sysobjects where xtype='U' and name='filial'")!tabela > 0 Then
    If ddaoDinnamus.GerarResultSet("select count(*) TotalFilial from filial")!TotalFilial > 0 Then
        VerificarTabelaFilial = True
    End If
End If

Exit Function
kjskjd:
MsgBox Err.Description
End Function

Function EncerrarEncomenda(nCodigoVenda As Double) As Boolean
On Error GoTo kjskjd

cnConexaoUniversal.Execute "update itensorc set encomenda_encerrada=1,encomenda_dataencerrada=getdate() where codigo=" & nCodigoVenda

EncerrarEncomenda = True

Exit Function
kjskjd:
MsgBox Err.Description

End Function

Public Function RetornaCodigoTabelaDePreco(Optional cnConexao As ADODB.Connection, Optional bNaoFechaCnx As Boolean) As Integer
On Error GoTo kjskjd
Dim bConexaoAberta As Boolean
If cnConexao Is Nothing Then
    If Not cnConexaoUniversal Is Nothing Then
        If cnConexaoUniversal.State <> adStateOpen Then
           AbrirConexaoUniversal True
        Else
            bConexaoAberta = True
        End If
    End If
    Set cnConexao = cnConexaoUniversal
Else
   bConexaoAberta = True
End If
If Not bConexaoAberta Then
    FechaConexaoUniversal , True
End If

RetornaCodigoTabelaDePreco = cnConexao.Execute("select chaveunica from tabeladepreco order by chaveunica").Fields("chaveunica").Value

Exit Function
kjskjd:
MsgBox Err.Description
End Function


Function Sincronismo_AtualizarUltimaModificacao_Produto(nCodProd As Double, nLoja As Integer, dDaoCnx As DAO_DinnamuS.conexao) As Boolean
On Error GoTo kjskjd

If dDaoCnx.IniciarTransaction Then
   If Sincronismo_AtualizarUltimaModificacao_Produto_Acao(nCodProd, nLoja, dDaoCnx) Then
      Sincronismo_AtualizarUltimaModificacao_Produto = dDaoCnx.GravarTransacao
   Else
      dDaoCnx.DefazerTransacao
   End If
End If

Exit Function
kjskjd:
MsgBox Err.Description

End Function

Function Sincronismo_AtualizarUltimaModificacao_Produto_Acao(nCodProd As Double, nLoja As Integer, dDaoCnx As DAO_DinnamuS.conexao) As Boolean
On Error GoTo kjskjd

If Not dDaoCnx.ExecutaSQL("update cadproduto set Codigo=Codigo where chaveunica=" & nCodProd) Then Exit Function

If Not dDaoCnx.ExecutaSQL("update itensgradeproduto set Codigo=Codigo where codigo=" & nCodProd) Then Exit Function

If Not dDaoCnx.ExecutaSQL("update itenstabelapreco set codigoproduto=codigoproduto where codigoproduto in (select chaveunica from itensgradeproduto where codigo =" & nCodProd & ")") Then Exit Function

If Not dDaoCnx.ExecutaSQL("update estoquefilial set codigoproduto=codigoproduto where CodigoLoja = " & nLoja & " and codigoproduto in ( select chaveunica from itensgradeproduto where codigo =" & nCodProd & ")") Then Exit Function

Sincronismo_AtualizarUltimaModificacao_Produto_Acao = True

Exit Function
kjskjd:
MsgBox Err.Description

End Function
