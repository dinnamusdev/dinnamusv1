VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "RegrasDeNegocio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Private rstNotasUnificadas As New ADODB.Recordset
Private rstFormasDePagamento As New ADODB.Recordset
Private rstFormasDePagamento_Parcelas As New ADODB.Recordset
Private cl_rstChequesRecebidos As New Collection
Private dDaoRegraDeNegocio As New DAO_DinnamuS.Conexao


Public Function Unificacao_ListarCotacoesPendentes(dData As Date, clCotacoes As Collection) As ADODB.Recordset
On Error GoTo SDSKJ


Dim cStringComplementar As String

cStringComplementar = MontaSQL_ListaCotacoes(clCotacoes)

Set Unificacao_ListarCotacoesPendentes = dDaoUnificacao_Obj().GerarResultSet("select codigo,valor from dadosorc where data='" & Format(dData, "mm/dd/yy") & "' and isnull(recebido,'')<>'R' and isnull(recebido,'')<>'S' and isnull(feito,'')='S'" & IIf(Len(Trim(cStringComplementar)) > 0, " and not codigo in ( " & cStringComplementar & " ) ", ""))


Exit Function
SDSKJ:
MsgBox Err.Description
End Function

Public Function Unificacao_ListaDadosCotacoes_Itens(nCodigoVenda As Long) As ADODB.Recordset
On Error GoTo SDSKJ


Set Unificacao_ListaDadosCotacoes_Itens = dDaoUnificacao_Obj().GerarResultSet("select IO.* from itensorc io inner join dadosorc do on do.codigo=io.codigo where IO.codigo =" & nCodigoVenda & " and isnull(do.recebido,'')<>'S' and isnull(do.RECEBIDO,'')<>'R' AND  isnull(do.feito,'')='S'")


Exit Function
SDSKJ:
MsgBox Err.Description

End Function

Public Function Unificacao_ListaDadosCotacoes(clCotacoes As Collection) As ADODB.Recordset
On Error GoTo SDSKJ


Dim cStringFiltro As String

For i = 1 To clCotacoes.Count
    cStringFiltro = cStringFiltro & IIf(i > 1, ",", "") & clCotacoes(i)
Next


Set Unificacao_ListaDadosCotacoes = dDaoUnificacao_Obj().GerarResultSet("select do.codigo,do.vendedor, isnull(sum(io.total),0) ValorBruto , isnull(max(do.Desconto),0) Desconto , isnull(sum(io.total),0) -  isnull(max(do.Desconto),0)  ValorLiquido   from itensorc io inner join dadosorc do on do.codigo=io.codigo where IO.codigo in(" & cStringFiltro & ") and isnull(do.recebido,'')<>'R' AND isnull(do.recebido,'')<>'S'  and isnull(do.feito,'')='S' group by do.codigo,do.vendedor")


Exit Function
SDSKJ:
MsgBox Err.Description

End Function


Public Function Unificacao_VerificarExistenciaCotacao(nCodigoCotacao As Long) As Boolean
On Error GoTo jdkasjdka

Dim clCotacao As New Collection

clCotacao.Add nCodigoCotacao

If Unificacao_ListaDadosCotacoes(clCotacao).RecordCount > 0 Then
   Unificacao_VerificarExistenciaCotacao = True
End If

Exit Function
jdkasjdka:
MsgBox Err.Description
End Function

Private Function Unificacao_NotasUnificadas_Preparar() As Boolean
On Error GoTo kdfjfdkjk

Set rstNotasUnificadas = New ADODB.Recordset

With rstNotasUnificadas
    With .Fields
         .Append "CodigoNota", adBigInt
         .Append "Vendedor", adVarChar, 200
         .Append "ValorBruto", adCurrency
         .Append "Desconto", adCurrency
         .Append "ValorLiquido", adCurrency
    End With
    .Open , , adOpenStatic, adLockBatchOptimistic
End With

Unificacao_NotasUnificadas_Preparar = True

Exit Function
kdfjfdkjk:
MsgBox Err.Description
End Function

Public Function Unificacao_NotasUnificadas_Listar() As ADODB.Recordset
On Error GoTo kdfjfdkjk

Set Unificacao_NotasUnificadas_Listar = rstNotasUnificadas

Exit Function
kdfjfdkjk:
MsgBox Err.Description
End Function

Public Function Unificacao_NotasUnificadas_Excluir(nCodigoNota As Long) As Boolean
On Error GoTo kdfjfdkjk

If Unificacao_NotasUnificadas_Pesquisar(nCodigoNota) Then
   rstNotasUnificadas.Delete
End If

Unificacao_NotasUnificadas_Excluir = True


Exit Function
kdfjfdkjk:
MsgBox Err.Description
End Function
Public Function Unificacao_NotasUnificadas_Pesquisar(nCodigoNota As Long) As Boolean
On Error GoTo kdfjfdkjk

With rstNotasUnificadas
     If .RecordCount > 0 Then
        .MoveFirst
        .Find ("CodigoNota=" & nCodigoNota)
        If Not .EOF Then
           Unificacao_NotasUnificadas_Pesquisar = True
        End If
     End If
End With

Exit Function
kdfjfdkjk:
MsgBox Err.Description
End Function

Public Function Unificacao_NotasUnificadas_Incluir(nuNotaUnificacao As Entidade) As Boolean

On Error GoTo kdfjfdkjk

With rstNotasUnificadas
     .AddNew
     !CodigoNota = nuNotaUnificacao.CodigoNota
     !Desconto = nuNotaUnificacao.Desconto
     !Vendedor = nuNotaUnificacao.Vendedor
     !ValorBruto = nuNotaUnificacao.ValorBruto
     !ValorLiquido = nuNotaUnificacao.ValorLiquido
End With


Unificacao_NotasUnificadas_Incluir = True

Exit Function
kdfjfdkjk:
MsgBox Err.Description
End Function

Public Function Inicializar_Class() As Boolean
On Error GoTo kjskdjsk

If Not Unificacao_NotasUnificadas_Preparar() Then Exit Function

Inicializar_Class = True

Exit Function
kjskdjsk:
MsgBox Err.Description
End Function

Public Function ConexaoDAO() As DAO_DinnamuS.Conexao
On Error GoTo dkjskj

Set ConexaoDAO = dDaoUnificacao

Exit Function
dkjskj:
MsgBox Err.Description
End Function

Public Function Unificacao_FormaPagtoCotacao_Preparar() As Boolean
On Error GoTo skdjskj

Set rstFormasDePagamento = New ADODB.Recordset
Set rstFormasDePagamento_Parcelas = New ADODB.Recordset

With rstFormasDePagamento
    With .Fields
         .Append "CodigoForma", adBigInt
         .Append "Descricao", adVarChar, 200
         .Append "Dias", adInteger
         .Append "Valor", adCurrency
         .Append "AcionaTEF", adBoolean
         .Append "AceitaCheque", adBoolean
    End With
    .Open , , adOpenStatic, adLockBatchOptimistic
End With

With rstFormasDePagamento_Parcelas
    With .Fields
         .Append "CodigoForma", adInteger
         .Append "Parcela", adInteger
         .Append "Data", adDate, 200
         .Append "Valor", adCurrency
         .Append "AceitaCheque", adBoolean
    End With
    .Open , , adOpenStatic, adLockBatchOptimistic
End With

Unificacao_FormaPagtoCotacao_Preparar = True

Exit Function
skdjskj:
MsgBox Err.Description

End Function
Public Function Unificacao_FormaPagtoCotacao_Procurar(nCodigoForma As Integer) As Boolean
On Error GoTo sdkjskdjk
Dim bAchou As Boolean

With rstFormasDePagamento
     If .RecordCount > 0 Then
        .MoveFirst
        .Find ("CodigoForma=" & nCodigoForma)
        If Not .EOF Then
           bAchou = True
        End If
     End If
End With

Unificacao_FormaPagtoCotacao_Procurar = bAchou

Exit Function
sdkjskdjk:
MsgBox Err.Description

End Function


Public Function Unificacao_FormaPagtoCotacao_Listar() As ADODB.Recordset
On Error GoTo sdkjskdjk

Set Unificacao_FormaPagtoCotacao_Listar = rstFormasDePagamento

Exit Function
sdkjskdjk:
MsgBox Err.Description

End Function

Public Function Unificacao_FormaPagtoCotacao_Parcelas_LimparFiltro() As Boolean
On Error GoTo sdkjskdjk

rstFormasDePagamento_Parcelas.Filter = adFilterNone

Unificacao_FormaPagtoCotacao_Parcelas_LimparFiltro = True

Exit Function
sdkjskdjk:
MsgBox Err.Description

End Function

Public Function Unificacao_FormaPagtoCotacao_Parcelas_Listar(Optional nCodigoForma As Integer) As ADODB.Recordset
On Error GoTo sdkjskdjk

rstFormasDePagamento_Parcelas.Filter = adFilterNone
If nCodigoForma > 0 Then
   rstFormasDePagamento_Parcelas.Filter = "CodigoForma=" & nCodigoForma
End If

Set Unificacao_FormaPagtoCotacao_Parcelas_Listar = rstFormasDePagamento_Parcelas

Exit Function
sdkjskdjk:
MsgBox Err.Description

End Function

Public Function Unificacao_FormaPagtoCotacao_Incluir(nCodigoForma As Integer, cDescricao As String, nDias As Integer, nValor As Currency, nCodigoLoja As Integer, dDataPrimeiroVencimento As Date, nNumeroParcelas As Integer, cAcionaTEF As String, nIntervalo As Integer, cUtilizarGerenciadorParcelas As String, bACeitaCheque As Boolean) As Boolean
On Error GoTo sdkjskdjk

'Dim rstDadosDetalhesForma As ADODB.Recordset
Dim bAcionaTEF As Boolean
'Set rstDadosDetalhesForma = Unificacao_FormaDePagamento_ConsultarDetalhes(nCodigoForma, nCodigoLoja)
bAcionaTEF = IIf(cAcionaTEF = "N", False, True)

With rstFormasDePagamento
    .AddNew
    !CodigoForma = nCodigoForma
    !Descricao = cDescricao
    !Dias = nDias
    !Valor = nValor
    !AcionaTEF = bAcionaTEF
    !AceitaCheque = bACeitaCheque
End With

If UCase(cUtilizarGerenciadorParcelas) = "S" Then
   If Not Unificacao_FormaPagtoCotacao_ComGeradorParcelas(nCodigoForma, n_CodigoLoja, nValor, bACeitaCheque) Then Exit Function
Else
   If Not Unificacao_FormaPagtoCotacao_Parcela_GerarParcelas(nCodigoForma, nIntervalo, dDataPrimeiroVencimento, nNumeroParcelas, nValor, bACeitaCheque) Then Exit Function
End If

Unificacao_FormaPagtoCotacao_Incluir = True

Exit Function
sdkjskdjk:
MsgBox Err.Description

End Function
Public Function Unificacao_FormaPagtoCotacao_Parcela_NumeroUltimaParcela() As Integer
On Error GoTo skdjskj


With rstFormasDePagamento_Parcelas
     If .RecordCount > 0 Then
        .MoveLast
        Unificacao_FormaPagtoCotacao_Parcela_NumeroUltimaParcela = !Parcela + 1
     Else
        Unificacao_FormaPagtoCotacao_Parcela_NumeroUltimaParcela = 1
     End If
End With



Exit Function
skdjskj:
MsgBox Err.Description
End Function
Public Function Unificacao_FormaPagtoCotacao_Parcela_GerarParcelas(nCodigoForma As Integer, nIntervalo As Integer, dDataInicial As Date, nNumeroParcelas As Integer, nValorFormaPagamento As Currency, bACeitaCheque As Boolean) As Boolean
On Error GoTo dkfjdkjk
Dim dDataVencimento As Date
Dim clValores As New Collection
Dim nParcela As Integer

dDataVencimento = dDataInicial

Set clValores = Unificacao_DividirParcelasArredondando(nValorFormaPagamento, nNumeroParcelas)

nParcela = Unificacao_FormaPagtoCotacao_Parcela_NumeroUltimaParcela

For i = 1 To nNumeroParcelas

    If Not Unificacao_FormaPagtoCotacao_Parcela_Incluir(nCodigoForma, nParcela, dDataVencimento, clValores(i), bACeitaCheque) Then Exit Function
    
    nParcela = nParcela + 1
    
    dDataVencimento = dDataVencimento + nIntervalo
    
Next


Unificacao_FormaPagtoCotacao_Parcela_GerarParcelas = True

Exit Function
dkfjdkjk:
MsgBox Err.Description

End Function
Public Function Unificacao_FormaPagtoCotacao_ComGeradorParcelas(nCodigoForma As Integer, nCodigoLoja As Integer, nValorForma As Currency, bACeitaCheque As Boolean) As Boolean
On Error GoTo sdkjskj

Dim rstTmp_DadosParcelaForma As ADODB.Recordset
Dim nParcela As Integer

nParcela = Unificacao_FormaPagtoCotacao_Parcela_NumeroUltimaParcela()

Set rstTmp_DadosParcelaForma = Unificacao_FormaDePagamento_ConsultarDetalhes_Parcelamento(nCodigoForma, nCodigoLoja)


With rstTmp_DadosParcelaForma
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                  If Not Unificacao_FormaPagtoCotacao_Parcela_Incluir(nCodigoForma, nParcela, Date + IIf(IsNull(!Dias), 0, !Dias), Round(nValorForma * !Percentual / 100, 2), bACeitaCheque) Then Exit Function
                  
                  nParcela = nParcela + 1
                  
                  .MoveNext
        Wend
     End If
End With

Unificacao_FormaPagtoCotacao_ComGeradorParcelas = True
Exit Function
sdkjskj:
MsgBox Err.Description
End Function

Public Function Unificacao_DividirParcelasArredondando(nValorTotal As Currency, nNumeroParcela As Integer) As Collection
On Error GoTo kdjskj
Dim clValores As New Collection
Dim nValorParcela As Currency

nValorParcela = Round(nValorTotal / nNumeroParcela, 2)

If nValorParcela * nNumeroParcela <> nValorTotal Then 'Precisa arrendondar
   Dim nValorDif As Currency
   If nValorParcela * nNumeroParcela > nValorTotal Then
       nValorDif = (nValorParcela * nNumeroParcela) - nValorTotal
   Else
      nValorDif = nValorTotal - (nValorParcela * nNumeroParcela)
   End If
End If

For i = 1 To nNumeroParcela

    If nValorDif > 0 And i = nNumeroParcela Then
       nValorParcela = nValorParcela + nValorDif
    End If
    clValores.Add nValorParcela
Next

Set Unificacao_DividirParcelasArredondando = clValores

Exit Function
kdjskj:
MsgBox Err.Description
End Function
Public Function Unificacao_FormaPagtoCotacao_Parcela_Incluir(nCodigoForma As Integer, nParcela As Integer, dData As Date, nValor As Currency, bACeitaCheque As Boolean) As Boolean
On Error GoTo sdkjskdjk

With rstFormasDePagamento_Parcelas
    .AddNew
    !CodigoForma = nCodigoForma
    !Parcela = nParcela
    !Data = dData
    !Valor = nValor
    !AceitaCheque = bACeitaCheque
End With

Unificacao_FormaPagtoCotacao_Parcela_Incluir = True

Exit Function
sdkjskdjk:
MsgBox Err.Description

End Function
Public Function Unificacao_FormaPagtoCotacao_Parcela_Alterar(nParcela As Integer, dDataVencimento As Date, nValor As Currency) As Boolean
On Error GoTo sdkjskdjk

With rstFormasDePagamento_Parcelas
     .Find "Parcela=" & nParcela
     If Not .EOF Then
        !Data = dDataVencimento
        !Valor = nValor
        .UpdateBatch adAffectCurrent
     End If
     
End With

Unificacao_FormaPagtoCotacao_Parcela_Alterar = True

Exit Function
sdkjskdjk:
MsgBox Err.Description

End Function


Public Function Unificacao_FormaPagtoCotacao_Remover(nCodigoForma As Integer) As Boolean
On Error GoTo sdkjskdjk

    
Set rstFormasDePagamento_Parcelas = Unificacao_FormaPagtoCotacao_Parcelas_Listar(nCodigoForma)
With rstFormasDePagamento_Parcelas
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                 .Delete
                 .MoveNext
        Wend
     End If
End With

rstFormasDePagamento_Parcelas.Filter = adFilterNone

With rstFormasDePagamento
    .Find ("CodigoForma=" & nCodigoForma)
    If Not .EOF Then
        .Delete
        If .RecordCount > 0 Then
           .MoveLast
        Else
           .MoveNext
        End If
    End If
End With

Unificacao_FormaPagtoCotacao_Remover = True

Exit Function
sdkjskdjk:
MsgBox Err.Description

End Function
Public Function Unificacao_FormaDePagamento_ConsultarDetalhes_Parcelamento(nCodigoForma As Integer, nCodigoLoja As Integer) As ADODB.Recordset
On Error GoTo dkjsdksj
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dDaoUnificacao_Obj().GerarResultSet("select tpp.parcela,tpp.percentual,tpp.dias from tiposdepagamentos tp inner join tabparcPagto tpp on tpp.codigo=tp.chaveunica  where tp.codigo= " & nCodigoForma & " and tp.loja=" & nCodigoLoja)

Set Unificacao_FormaDePagamento_ConsultarDetalhes_Parcelamento = rstTmp

Exit Function
dkjsdksj:
MsgBox Err.Description
End Function

Public Function Unificacao_FormaDePagamento_ConsultarDetalhes(nCodigoForma As Integer, nCodigoLoja As Integer) As ADODB.Recordset
On Error GoTo dkjsdksj
Dim rstTmp As New ADODB.Recordset

Set rstTmp = dDaoUnificacao_Obj().GerarResultSet("select codigo,isnull(descricao,'') descricao ,isnull(tef,'') tef , isnull(intervalo,'0') intervalo ,  isnull(utilizacheque,'0') utilizacheque  from tiposdepagamentos where codigo= " & nCodigoForma & " and loja=" & nCodigoLoja)

Set Unificacao_FormaDePagamento_ConsultarDetalhes = rstTmp
Exit Function
dkjsdksj:
MsgBox Err.Description
End Function


Public Function Unificacao_FormaDePagamento_SomarValores() As Currency
On Error GoTo skdjskj

Dim nValorSomatoriaForma As Currency
Dim rstForma_Tmp As ADODB.Recordset

Set rstForma_Tmp = Unificacao_FormaPagtoCotacao_Listar()

If Not rstForma_Tmp Is Nothing Then
    With rstForma_Tmp
         If .RecordCount > 0 Then
            .MoveFirst
            While Not .EOF
            
                      nValorSomatoriaForma = nValorSomatoriaForma + !Valor
                      
                      .MoveNext
            Wend
         End If
    End With
End If

Unificacao_FormaDePagamento_SomarValores = nValorSomatoriaForma

Exit Function

skdjskj:
MsgBox Err.Description

End Function


Public Function Unificacao_FormaDePagamento_ChequesRecebidos_Definir(nCodigoForma As Integer, rstCheques As ADODB.Recordset) As Boolean
On Error GoTo skdjsk

If Colecao_VerificarExisteItem(CStr(nCodigoForma), cl_rstChequesRecebidos) Then
    cl_rstChequesRecebidos.Remove (CStr(nCodigoForma))
End If
cl_rstChequesRecebidos.Add rstCheques, CStr(nCodigoForma)

If Not Unificacao_FormaDePagamento_RedefinirValoresParcelas(nCodigoForma) Then Exit Function

Unificacao_FormaDePagamento_ChequesRecebidos_Definir = True


Exit Function
skdjsk:
MsgBox Err.Description
End Function

Public Function Unificacao_FormaDePagamento_ChequesRecebidos(nCodigoForma As Integer) As ADODB.Recordset
On Error GoTo skdjsk

Set Unificacao_FormaDePagamento_ChequesRecebidos = cl_rstChequesRecebidos(CStr(nCodigoForma))


Exit Function
skdjsk:
MsgBox Err.Description
End Function

Public Function Unificacao_FormaDePagamento_ChequesRecebidos_Eliminar(nCodigoForma As Integer) As Boolean
On Error GoTo skdjsk


cl_rstChequesRecebidos.Remove CStr(nCodigoForma)


Unificacao_FormaDePagamento_ChequesRecebidos_Eliminar = True

Exit Function
skdjsk:
MsgBox Err.Description

End Function


Function Unificacao_FormaDePagamento_RedefinirValoresParcelas(nCodigoForma As Integer) As Boolean
On Error GoTo sdjsjdsk

Dim rstParcelasFormaDePagamento As ADODB.Recordset
Dim rstChequesRecebidos_FormaDePagamento As New ADODB.Recordset

Set rstChequesRecebidos_FormaDePagamento = Unificacao_FormaDePagamento_ChequesRecebidos(nCodigoForma)

Set rstParcelasFormaDePagamento = Unificacao_FormaPagtoCotacao_Parcelas_Listar(nCodigoForma)


With rstParcelasFormaDePagamento
      If .RecordCount > 0 Then
         .MoveFirst
         While Not .EOF
                   !Valor = rstChequesRecebidos_FormaDePagamento!Valor
                   !Data = rstChequesRecebidos_FormaDePagamento!Vencimento
                   rstChequesRecebidos_FormaDePagamento.MoveNext
                   .MoveNext
         Wend
      End If
End With

If Not Unificacao_FormaPagtoCotacao_Parcelas_LimparFiltro() Then Exit Function

Unificacao_FormaDePagamento_RedefinirValoresParcelas = True

Exit Function
sdjsjdsk:
MsgBox Err.Description

End Function


