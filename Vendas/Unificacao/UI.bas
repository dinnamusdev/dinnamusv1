Attribute VB_Name = "mod_UI"
Function ConsultarCliente_UI(cTipobusca As String, cValorBusca As String, nCodigoLoja As Integer) As Collection
On Error GoTo kdfjdkfj
Dim clDados As New Collection

If cTipobusca = "Nome" Then
  Set clDados = ConsultarCliente_Nome(cValorBusca, nCodigoLoja)
End If

Set ConsultarCliente_UI = clDados

Exit Function
kdfjdkfj:
MsgBox Err.Description
End Function

Public Function ConsultarCliente_Nome_Inicializa(nCodigoLoja As Integer) As Boolean
On Error GoTo kdfjdkfj
Dim clDados As New Collection

Dim bBusca As New Metodos_Aux.c_Grid_Busca
Dim cColunas As New Metodos_Aux.c_Grid_Colunas
Dim clBuscas As New Collection
Dim clColunas As New Collection

Dim bRetorno As Boolean

With cColunas
    .Nome = "Codigo"
    .Tamanho = 1500
End With

clColunas.Add cColunas

Set cColunas = New Metodos_Aux.c_Grid_Colunas

With cColunas
    .Nome = "Nome Cliente"
    .Tamanho = 5500
End With

clColunas.Add cColunas

With bBusca
     .Caption = "Nome do Cliente"
     .NomeCampo = "Nome"
     .OperadorBusca = "LIKE"
End With

clBuscas.Add bBusca

bRetorno = maGrid_Cliente.Inicializa(dDaoUnificacao_Obj(), "select codigo,nome from clientes where loja=" & nCodigoLoja & " order by nome", clColunas, "Localizar Cliente", 7500, 7500, True, clBuscas)
'bRetorno = maGrid_Cliente.Inicializa(dDaoUnificacao_Obj(), "select codigo,nome from clientes where loja=" & nCodigoLoja & " order by nome", clColuna, clBusca, "Localizar Cliente", 7500, 7500)

ConsultarCliente_Nome_Inicializa = bRetorno

Exit Function
kdfjdkfj:
MsgBox Err.Description

End Function


Public Function ConsultarCliente_Nome(cTextoBusca As String, nCodigoLoja As Integer) As Collection
On Error GoTo kdfjdkfj

Dim clDadosBuscaCliente As New Collection

If Not ConsultarCliente_Nome_Inicializa(nCodigoLoja) Then
    MsgBox "Não inicializou o grid de consulta", vbExclamation
    Exit Function
End If
 
Set clDadosBuscaCliente = maGrid_Cliente.Exibir_Form(cTextoBusca, 0, False)

Set ConsultarCliente_Nome = clDadosBuscaCliente



Exit Function
kdfjdkfj:
MsgBox Err.Description
End Function

Public Function ConsultarCliente_Codigo(nCodigoCliente As Long, nCodigoLoja As Integer) As Collection
On Error GoTo kdfjdkfj

Dim clDadosBuscaCliente As New Collection
Dim rstTmp As New ADODB.Recordset
Set rstTmp = dDaoUnificacao_Obj.GerarResultSet("select codigo,nome from clientes where codigo=" & nCodigoCliente & " and loja=" & nCodigoLoja)

With rstTmp
     If .RecordCount > 0 Then
        .MoveFirst
        clDadosBuscaCliente.Add .Fields("Codigo").Value, "Codigo"
        clDadosBuscaCliente.Add .Fields("Nome").Value, "Nome"
     End If
End With

Set ConsultarCliente_Codigo = clDadosBuscaCliente

Exit Function
kdfjdkfj:
MsgBox Err.Description
End Function



Public Function ConsultarCotacao_Inicializar(nCodigoLoja As Integer, clListaCotacoesSelecionadas As Collection) As Boolean
On Error GoTo jskjkd
Dim bRetorno As Boolean

Dim cgc_Colunas As New c_Grid_Colunas
Dim cgc_Busca As New c_Grid_Busca
Dim clColunas_GridCotacao As New Collection
Dim clBusca_GridCotacao As New Collection
Dim cStringCompl As String

cgc_Colunas.Nome = "Cliente"
cgc_Colunas.Tamanho = 2500
clColunas_GridCotacao.Add cgc_Colunas

Set cgc_Colunas = New c_Grid_Colunas
cgc_Colunas.Nome = "Data"
cgc_Colunas.Tamanho = 1300
cgc_Colunas.Mascara = "dd/MM/yyyy"
clColunas_GridCotacao.Add cgc_Colunas

Set cgc_Colunas = New c_Grid_Colunas
cgc_Colunas.Nome = "Vendedor"
cgc_Colunas.Tamanho = 2200
clColunas_GridCotacao.Add cgc_Colunas

Set cgc_Colunas = New c_Grid_Colunas
cgc_Colunas.Nome = "Valor Bruto"
cgc_Colunas.Tamanho = 1500
cgc_Colunas.Mascara = "##,##0.00 "
cgc_Colunas.Alinhamento = MSDataGridLib.AlignmentConstants.dbgRight
clColunas_GridCotacao.Add cgc_Colunas

Set cgc_Colunas = New c_Grid_Colunas
cgc_Colunas.Nome = "Desconto"
cgc_Colunas.Tamanho = 1500
cgc_Colunas.Mascara = "##,##0.00 "
cgc_Colunas.Alinhamento = MSDataGridLib.AlignmentConstants.dbgRight
clColunas_GridCotacao.Add cgc_Colunas

Set cgc_Colunas = New c_Grid_Colunas
cgc_Colunas.Nome = "Total Liquido"
cgc_Colunas.Tamanho = 1500
cgc_Colunas.Mascara = "##,##0.00 "
cgc_Colunas.Alinhamento = MSDataGridLib.AlignmentConstants.dbgRight
clColunas_GridCotacao.Add cgc_Colunas

Set cgc_Colunas = New c_Grid_Colunas
cgc_Colunas.Nome = "Codigo"
cgc_Colunas.Tamanho = 1000
clColunas_GridCotacao.Add cgc_Colunas

Set cgc_Colunas = New c_Grid_Colunas
cgc_Colunas.Nome = "Loja"
cgc_Colunas.Tamanho = 1000
clColunas_GridCotacao.Add cgc_Colunas

Set cgc_Busca = New c_Grid_Busca
cgc_Busca.Caption = "Nome Cliente"
cgc_Busca.NomeCampo = "DO.CLIENTE"
cgc_Busca.OperadorBusca = "LIKE"
clBusca_GridCotacao.Add cgc_Busca


Set cgc_Busca = New c_Grid_Busca
cgc_Busca.Caption = "Data"
cgc_Busca.NomeCampo = "DO.DATA"
cgc_Busca.OperadorBusca = "BETWEEN"
cgc_Busca.Mascara = "99/99/99"
clBusca_GridCotacao.Add cgc_Busca

cStringCompl = MontaSQL_ListaCotacoes(clListaCotacoesSelecionadas)


Dim cStringSQL As String
cStringSQL = "SELECT DO.CLIENTE,DO.DATA,V.NOME ,DO.TOTALBRUTO + ISNULL(DO.DESCONTO,0) TOTALBRUTO, DO.DESCONTO, DO.TOTALBRUTO  LIQUIDO ,DO.CODIGO,DO.LOJA" & _
"    FROM DADOSORC DO " & _
"        INNER JOIN VENDEDOR V " & _
"            ON V.CODIGO=DO.CODVENDEDOR AND DO.LOJA=V.LOJA " & _
"    WHERE  DO.TOTALBRUTO >0 AND  isnull(DO.RECEBIDO,'')='N' AND isnull(DO.FEITO,'')='S' AND DO.LOJA=" & nCodigoLoja & IIf(Len(Trim(cStringCompl)) > 0, " and not do.codigo in (" & cStringCompl & ")", "") & _
"    ORDER BY DO.CODIGO"



bRetorno = maGrid_Cotacoes.Inicializa(dDaoUnificacao_Obj(), cStringSQL, clColunas_GridCotacao, "COTAÇÕES PENDENTES", 10000, 7500, True, clBusca_GridCotacao)

ConsultarCotacao_Inicializar = bRetorno

Exit Function
jskjkd:
MsgBox Err.Description
End Function



Public Function ConsultarCotacao_Consultar() As Collection
On Error GoTo skdjskj

Set ConsultarCotacao_Consultar = maGrid_Cotacoes.Exibir_Form(Date, 1, True, True)


Exit Function
skdjskj:
MsgBox Err.Description
End Function

Public Function MontaSQL_ListaCotacoes(clCotacoes As Collection) As String
On Error GoTo sdjskjk

Dim cStringComplementar As String
For i = 1 To clCotacoes.Count
    cStringComplementar = cStringComplementar & clCotacoes(i) & IIf(i < clCotacoes.Count And clCotacoes.Count > 1, ",", "")
Next

 MontaSQL_ListaCotacoes = cStringComplementar

Exit Function
sdjskjk:
MsgBox Err.Description
End Function



Public Function ConsultarFormasPagamento_Inicializar(nCodigoLoja As Integer, bConsumidor As Boolean) As Boolean
On Error GoTo skdjskj
Dim cgc_Colunas As New c_Grid_Colunas
Dim cgc_Busca As New c_Grid_Busca
Dim clColunas_GridFormasPagto As New Collection
Dim clBusca_GridFormasPagto As New Collection
Dim cStringSQL As String
Dim cStringFormasPermitidas As String
Dim bRetorno As Boolean

cStringFormasPermitidas = "'Caixa','Cartao de Credito'"

If Not bConsumidor Then
   cStringFormasPermitidas = cStringFormasPermitidas & ",'A Receber & Crediario','Cheques Recebidos'"
End If

cStringSQL = "select Codigo,Descricao,utilizacheque,intervalo,isnull(tef,'') tef,destino from tiposdepagamentos where isnull(bloqueado,0)=0 and loja=" & nCodigoLoja & "and destino in (" & cStringFormasPermitidas & ")"

With cgc_Colunas
     .Nome = "Codigo"
     .Tamanho = "1500"
End With
clColunas_GridFormasPagto.Add cgc_Colunas

Set cgc_Colunas = New c_Grid_Colunas
With cgc_Colunas
     .Nome = "Descrição"
     .Tamanho = "5000"
End With
clColunas_GridFormasPagto.Add cgc_Colunas

bRetorno = maGrid_FormaPagto.Inicializa(dDaoUnificacao_Obj(), cStringSQL, clColunas_GridFormasPagto, "Listagem de Formas de Pagamento", 5000, 5000, False)


ConsultarFormasPagamento_Inicializar = bRetorno
Exit Function
skdjskj:
MsgBox Err.Description

End Function

Function CapturarValorFormaDePagamento(cNomeForma As String, nValor As Currency, bCapturarDadosComplementares As Boolean, dDataPrimeiroVencimento As Date) As Collection
On Error GoTo skdjskdjk

Dim clDadosRetorno As New Collection
Dim clCampoCapturar As New Collection

If Not maCapturarValores.Iniciar("Forma de Pagamento : " & vbCrLf & "[ " & cNomeForma & " ]", 8000, 9000) Then Exit Function

maCapturarValores.AddCampo "Valor ..............:", "", "###,##0.00", CStr(nValor), eValor

If bCapturarDadosComplementares Then
  maCapturarValores.AddNovaLinha
  maCapturarValores.AddCampo "Nro. Parcelas ......:", "", "###", "1", eValor
  maCapturarValores.AddNovaLinha
  maCapturarValores.AddCampo "Data Primeiro Vencto:", "99/99/99", "dd/mm/yyyy", CStr(dDataPrimeiroVencimento), eData
End If

Set clDadosRetorno = maCapturarValores.Exibir()

If clDadosRetorno.Count > 0 Then
   Set CapturarValorFormaDePagamento = clDadosRetorno
End If


Exit Function
skdjskdjk:
MsgBox Err.Description
End Function


Function CapturarDadosComplementaresFormaPagamento(dPrimeiroVencimento As Date, cNomeForma As String) As Collection
On Error GoTo skdjskdjk

Dim clDadosRetorno As New Collection

Dim clCampoCapturar As New Collection

If Not maCapturarValores.Iniciar("Dados Complementares : " & vbCrLf & "[ " & cNomeForma & " ]", 8000, 9000) Then Exit Function
maCapturarValores.AddCampo "Número de Parcelas ...:", "", "###", "1", eValor
maCapturarValores.AddNovaLinha
maCapturarValores.AddCampo "Data Primeiro Vencto..:", "99/99/99", "dd/mm/yyyy", CStr(dPrimeiroVencimento), eData

Set clCampoCapturar = maCapturarValores.Exibir()

If clCampoCapturar.Count > 0 Then
   clDadosRetorno.Add clCampoCapturar(1), "NumeroParcelas"
   clDadosRetorno.Add clCampoCapturar(2), "PrimeiroVencimento"
End If

Set CapturarDadosComplementaresFormaPagamento = clDadosRetorno


Exit Function
skdjskdjk:
MsgBox Err.Description
End Function

Function CapturarDadosCheques(cNomeCliente As String, cCPF As String, Optional clDadosCheques As Collection, Optional rstChequeRecebidosUnificacao As ADODB.Recordset) As ADODB.Recordset
On Error GoTo skdjsk

Dim rstDadosCapturados As New ADODB.Recordset
If rstChequeRecebidosUnificacao Is Nothing Then
    Dim clCheque As Collection
    For i = 1 To clDadosCheques.Count
        Set clCheque = clDadosCheques(i)
        If Not maCapturarCheques.CapturarCheques_AddCheque(clCheque("Valor"), clCheque("Vencimento")) Then
           MsgBox "Não foi possível adicionar o cheque", vbInformation
           Exit Function
        End If
    Next
Else
      If Not maCapturarCheques.CapturarCheques_SetarRecordSet(rstChequeRecebidosUnificacao) Then Exit Function
End If

Set CapturarDadosCheques = maCapturarCheques.CapturarCheques_Exibir(cNomeCliente, cCPF)

Exit Function
skdjsk:
MsgBox Err.Description
End Function


Function CapturarDadosCheques_Iniciar(nCodigoLoja As Integer) As Boolean
On Error GoTo skdjsk


If Not maCapturarCheques.CapturarCheques_Iniciar(dDaoUnificacao_Obj(), nCodigoLoja, "Cadastro de Cheques", 5000, 6500) Then
   MsgBox "Não foi possível iniciar a captura de cheques", vbInformation
   Exit Function
End If

CapturarDadosCheques_Iniciar = True

Exit Function
skdjsk:
MsgBox Err.Description
End Function

Public Function Colecao_VerificarExisteItem(cIndice As String, clColecao As Collection) As Boolean
On Error GoTo kdjaskdasjk

clColecao.Item cIndice

Colecao_VerificarExisteItem = True

Exit Function
kdjaskdasjk:

End Function


Public Function CapturarDados_Parcelas(dData As Date, nValor As Currency) As Collection
On Error GoTo skdjsk

With maCapturarValores
    If Not .Iniciar("Dados da Parcela", 8000, 9000) Then Exit Function
    
    If Not .AddCampo("Vencimento...: ", "99/99/99", "dd/mm/yyyy", CStr(dData), eData) Then Exit Function
    
    .AddNovaLinha
    
    If Not .AddCampo("Valor........: ", "", "##,##0.00", CStr(nValor), eValor) Then Exit Function
        
    Set CapturarDados_Parcelas = .Exibir()
End With



Exit Function
skdjsk:
MsgBox Err.Description

End Function

Public Function CarregarDadosDoCaixaAberto() As Collection
On Error GoTo skdjsk


Exit Function
skdjsk:
MsgBox Err.Description

End Function
