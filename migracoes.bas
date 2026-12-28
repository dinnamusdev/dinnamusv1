Attribute VB_Name = "Module2"
'-----------------------------------
'migracao contas a pagar
'-----------------------------------
Public rw_ArquivoTmp As TextStream
Public ts_ArquivoTmp As TextStream
Public fso As New FileSystemObject

Public nContador As Long
Public dDao As New DAO_DinnamuS.conexao
Public clPalavras As New Collection
Public Function InicilizarclPalavras()
clPalavras.Add "01-MERCADAO DA MADEIRA LTDA"
clPalavras.Add "CS-LOJA Gestor Empresarial"
clPalavras.Add "Relacao Geral de Titulos"
clPalavras.Add "Emissao     Titulo          Cod"
clPalavras.Add "Total Fornec"
clPalavras.Add "Total C. Custo    :"
clPalavras.Add "------------------------------------"
clPalavras.Add "========================================="
clPalavras.Add "MERCADAO LTDA"
clPalavras.Add "============================"
clPalavras.Add ""
clPalavras.Add ""
clPalavras.Add "NP   Dt Ult Pagto"
clPalavras.Add "                             "
clPalavras.Add "Grande Total :"


End Function
Function IniciarMigracao()

dDao.AbrirConexaoUniversal True

dDao.ExecutaSQL "DELETE FROM fornecedores"

dDao.ExecutaSQL "DELETE FROM APAGAR_CentroDeCusto"

dDao.ExecutaSQL "DELETE FROM apagar"

nContador = 1

InicilizarclPalavras

MigrarFinanceiro_Apagar

End Function
Public Function MigrarFinanceiro_Apagar()

Dim clInformacaoRelevante As New Collection

Set clInformacaoRelevante = MigrarFinanceiro("C:\Documents and Settings\Administrador\Desktop\apagar3\apagar3.TXT")

PrepararInformacoesParaPersistencia clInformacaoRelevante

End Function
Public Function MigrarFinanceiro(cNomeArquivo As String) As Collection
Dim cConteudoDoArquivo As String
Dim vrLinhas As Variant
Dim clInformacaoRelevante As New Collection
cConteudoDoArquivo = LerArquivo_Novo(cNomeArquivo)

vrLinhas = Split(Replace(cConteudoDoArquivo, vbLf, ""), vbCr)

For i = 0 To UBound(vrLinhas) - 1
    If Len(Trim(vrLinhas(i))) > 0 Then
        If Len(LTrim(RTrim(vrLinhas(i)))) > 2 Then
            If Not VerificarPalavra(CStr(vrLinhas(i))) Then
               clInformacaoRelevante.Add vrLinhas(i)
            End If
        End If
    End If

Next

Set MigrarFinanceiro = clInformacaoRelevante

End Function


Public Function VerificarPalavra(cPalavra As String) As Boolean
On Error GoTo skdjskj


For i = 1 To clPalavras.Count
    If Left(RTrim(LTrim(cPalavra)), Len(clPalavras(i))) = clPalavras(i) Then
       VerificarPalavra = True
       Exit For
    End If
Next





Exit Function
skdjskj:
MsgBox Err.Description
End Function


Function PrepararInformacoesParaPersistencia(clInformacoes As Collection)

Dim clFornecedor As New Collection
Dim nCentroDeCusto As Integer
Dim clDadosDuplicataPrimeiraLinha As New Collection
Dim bPular As Boolean
For i = 1 To clInformacoes.Count

    Debug.Print clInformacoes(i)
    
    If clInformacoes(i) Like "*Aberto*" Then
        'MsgBox "Ta aqui"
    End If
    
    If InStr(clInformacoes(i), "Fornecedor  :") > 0 Then
            
            Set clFornecedor = GravarFornecedor(clInformacoes(i))
               
    ElseIf InStr(clInformacoes(i), "C. Custo    :") > 0 Then
            nCentroDeCusto = GravarInformacoesCentroDeCusto(Replace(clInformacoes(i), "C. Custo    :", ""))
    End If
          
    If Left(clInformacoes(i), 8) Like "##/##/##" Then
    
       Set clDadosDuplicataPrimeiraLinha = GravarInformacoesDuplicataFornecedor_PrimeiraLinha(clInformacoes(i))
       bPular = True
       
          
    End If
    
    
        If clDadosDuplicataPrimeiraLinha.Count > 0 And clInformacoes(i) <> "" Then
            If Not clInformacoes(i) Like "*Aberto*" Then
               i = i + 1
            End If
               
            GravarInformacoesDuplicataFornecedor_SegundaLinha clFornecedor, nCentroDeCusto, clInformacoes(i), clDadosDuplicataPrimeiraLinha
             
            Set clDadosDuplicataPrimeiraLinha = New Collection
            
        End If
    
Next


End Function
Function GravarInformacoesCentroDeCusto(cLinha As String)


Dim vrDadosCentroCusto As Variant
Dim nCodigoCentroCusto As Integer
Dim cNomeCentroDeCusto As String

vrDadosCentroCusto = Split(cLinha, "-")

If dDao.GerarResultSet("select 1 from APAGAR_CentroDeCusto where codigo=" & vrDadosCentroCusto(0)).RecordCount = 0 Then
   dDao.ExecutaSQL "insert into APAGAR_CentroDeCusto(codigo,nome,LOJA) values (" & vrDadosCentroCusto(0) & ",'" & vrDadosCentroCusto(1) & "',1)"
End If

GravarInformacoesCentroDeCusto = CInt(vrDadosCentroCusto(0))

End Function
Function GravarInformacoesDuplicataFornecedor_SegundaLinha(clFornecedor As Collection, nCentroCusto As Integer, cLinha As String, clDadosPrimeiroLinha As Collection) As Collection
Dim cNP As String, dDtUltPagto As Date, nTaxas As Currency
Dim nDescontos  As Currency
Dim nValorPagtos As Currency
Dim nValorTitulo As Currency
Dim cSituacao As String
Dim nCodigoTitulo As Long

   
If clDadosPrimeiroLinha("Situacao") = "Liquidado" Then
   cSituacao = "Q"
ElseIf clDadosPrimeiroLinha("Situacao") = "Bx Parcial" Then
      cSituacao = "A"
ElseIf clDadosPrimeiroLinha("Situacao") = "Aberto" Then
     cSituacao = "N"
End If
If cSituacao <> "N" Then
    nValorPagtos = Replace(Mid(cLinha, 111, 11), ".", "")
    dDtUltPagto = CDate(Mid(cLinha, 62, 8))
    nTaxas = Replace(Mid(cLinha, 79, 11), ".", "")
    nDesconto = Replace(Mid(cLinha, 94, 11), ".", "")
End If

nValorTitulo = CCur(clDadosPrimeiroLinha("ValorTitulo")) + nValorPagtos - nTaxas + nDescontos
 
 
If dDao.GerarResultSet("select * from apagar where obs='" & nContador & "'").RecordCount = 0 Then
   dDao.ExecutaSQL "insert into apagar(titulo,codcliente,nome,emissao,vencimento,dataresto,valorrestante,valor,loja,centrodecusto,situacao,obs) values ('" & clDadosPrimeiroLinha("Titulo") & "','" & clFornecedor(1) & "','" & clFornecedor(2) & "','" & Format(clDadosPrimeiroLinha("Emissao"), "mm/dd/yy") & "','" & Format(clDadosPrimeiroLinha("Vencimento"), "mm/dd/yy") & "','" & Format(clDadosPrimeiroLinha("Vencimento"), "mm/dd/yy") & "'," & Replace(CStr(clDadosPrimeiroLinha("ValorTitulo")), ",", ".") & "," & Replace(CStr(nValorTitulo), ",", ".") & ",1," & nCentroCusto & ",'" & cSituacao & "','" & nContador & "')"
   If cSituacao <> "N" Then
      nCodigoTitulo = dDao.GerarResultSet("select codigo from apagar where obs='" & nContador & "'")!Codigo
   End If
End If

If cSituacao <> "N" Then
    dDao.ExecutaSQL "insert into baixapag(codigo,titulo,datapagamento,valorpago,valorjuros,desconto, valorsemjuros) values(" & nCodigoTitulo & ",'" & clDadosPrimeiroLinha("Titulo") & "','" & Format(dDtUltPagto, "mm/dd/yy") & "'," & Replace(CStr(nValorPagtos), ",", ".") & "," & Replace(CStr(nTaxas), ",", ".") & "," & Replace(CStr(nDescontos), ",", ".") & "," & Replace(CStr(nValorTitulo), ",", ".") & ")"
End If

nContador = nContador + 1

End Function

Function GravarInformacoesDuplicataFornecedor_PrimeiraLinha(cLinha As String) As Collection
Dim clDadosPrimeiraLinha As New Collection
Dim dEmissao  As Date, cTitulo As String, cCod As String, cNomeFornecedor As String
Dim dVencimento    As Date, nValorTitulo As Currency, cSituacao As String

dEmissao = CDate(Left(cLinha, 8))
cTitulo = LTrim(RTrim(Mid(cLinha, 13, 15)))
dVencimento = CDate(Mid(cLinha, 96, 8))
nValorTitulo = Replace(Mid(cLinha, 111, 11), ".", "")
cSituacao = Mid(cLinha, 123, 10)

With clDadosPrimeiraLinha
      .Add dEmissao, "Emissao"
      .Add cTitulo, "Titulo"
      .Add dVencimento, "Vencimento"
      .Add nValorTitulo, "ValorTitulo"
      .Add cSituacao, "Situacao"
End With


Set GravarInformacoesDuplicataFornecedor_PrimeiraLinha = clDadosPrimeiraLinha

End Function
Function GravarFornecedor(cLinha As String) As Collection

Dim clDadosFornecedores As New Collection
Dim vrDadosFornecedor As Variant

vrDadosFornecedor = Split(Replace(cLinha, "Fornecedor  :", ""), "-")

If dDao.GerarResultSet("select 1 from  fornecedores where codigo=" & vrDadosFornecedor(0)).RecordCount = 0 Then
   dDao.ExecutaSQL "insert into fornecedores (codigo,nome,loja) values (" & vrDadosFornecedor(0) & ",'" & vrDadosFornecedor(1) & "',1)"
End If


clDadosFornecedores.Add CInt(vrDadosFornecedor(0))
clDadosFornecedores.Add vrDadosFornecedor(1)


Set GravarFornecedor = clDadosFornecedores

End Function

'-----------------------------------
'migracao contas a receber
'-----------------------------------


Function IniciarMigracaoContasAReceber()
Dim clDadosRelavantes As New Collection


dDao.AbrirConexaoUniversal True

dDao.ExecutaSQL "DELETE FROM clientes"

dDao.ExecutaSQL "DELETE FROM areceber"

InicilizarclPalavras_ContasAReceber

Set clDadosRelavantes = MigrarFinanceiro("C:\Documents and Settings\Administrador\Desktop\CONTASARECEBER\CONTASARECEBER_3.TXT")

ProcessarLinhas clDadosRelavantes

End Function


Public Function InicilizarclPalavras_ContasAReceber()
clPalavras.Add "============================================================="
clPalavras.Add "01-MERCADAO DA MADEIRA LTDA"
clPalavras.Add "CS-LOJA Gestor"
clPalavras.Add "Posicao de Cliente"
clPalavras.Add "Codigo - Nome do Cliente"
clPalavras.Add "Titulo          Tp Emissao"
clPalavras.Add "================================"
clPalavras.Add "--------------------------------"
clPalavras.Add "====================================="
clPalavras.Add ""
clPalavras.Add "Total Aberto Cliente"
clPalavras.Add "Total Liquidado Cliente"
clPalavras.Add "Grande Total  Aberto"
clPalavras.Add "Grande Total  Liquidado"

End Function


Function LerArquivo_Novo(cNomeDoArquivo As String, Optional frmForm As Form) As String
On Error GoTo SDKJDFKJ



    cNomeDoArquivo = Replace(cNomeDoArquivo, "\\", "\")
    
    Set ts_ArquivoTmp = fso.OpenTextFile(cNomeDoArquivo, ForReading, True)
     
    LerArquivo_Novo = ts_ArquivoTmp.ReadAll
    
    ts_ArquivoTmp.Close
 
Exit Function
SDKJDFKJ:
LerArquivo_Novo = Err.Number

End Function

Function ProcessarLinhas(clLinhasRelevantes As Collection)
Dim dcDuplicataCliente As New Duplicata
Dim dcbBaixaDuplicata As New Duplicata_Baixa

Dim nTotalCliente As Integer
Dim cCodigoCliente As String
Dim cNomeCliente As String
Dim cCodigoDuplicata As String
Dim cParcela As String
Dim dDataEmissao As Date
Dim dDataVencimento As Date
Dim cSituacaoPrincipal As String
Dim cSituacaoLinha1Duplicata As String
Dim nJuros As Currency
Dim nValorTitulo As Currency
Dim nValorPago As Currency
Dim nValorDesconto As Currency
Dim bNaoEstaAberta As Boolean
Dim bIniciandoNovaDuplicata As Boolean
Dim clDadosDuplicatas As New Collection
Dim nSequenciaDuplicata As Integer
Dim nValorRestante As Currency

For i = 1 To clLinhasRelevantes.Count
     
    If clLinhasRelevantes(i) Like "*##.#####*" Then  'Iniciando duplicatas de novo clientes'
       cCodigoCliente = Trim(Left(clLinhasRelevantes(i), 8))
       cNomeCliente = Trim(Mid(clLinhasRelevantes(i), 10, 38))
       PersistirClientes CInt(cCodigoCliente), cNomeCliente
    
       nTotalCliente = nTotalCliente + 1
    End If
    
    
    If Trim(clLinhasRelevantes(i)) Like "## ##/##/##*" Then 'duplicata com juros e/ou bx parcial
    
       
       cSituacaoPrincipal = Trim(Mid(clLinhasRelevantes(i), 79, 12))
       nJuros = IIf(Len(Trim(Mid(clLinhasRelevantes(i), 107, 8))) = 0, 0, Mid(clLinhasRelevantes(i), 107, 8))
       nValorPago = IIf(Len(Trim(Mid(clLinhasRelevantes(i), 123, 10))) = 0, 0, Mid(clLinhasRelevantes(i), 123, 10))
       nValorDesconto = IIf(Len(Trim(Mid(clLinhasRelevantes(i), 92, 10))) = 0, 0, Mid(clLinhasRelevantes(i), 92, 10))
       dDataVencimento = CDate(Mid(clLinhasRelevantes(i), 35, 8))
       
       If Len(Trim(cCodigoDuplicata)) = 0 Then
          If dcDuplicataCliente.cl_Duplicata_Baixa.Count = 0 Then
             nSequenciaDuplicata = nSequenciaDuplicata + 1
             If nSequenciaDuplicata = 3785 Then MsgBox "teste"
          End If
          dcDuplicataCliente.Codigo = nSequenciaDuplicata
          
          With dcbBaixaDuplicata
               .Codigo = nSequenciaDuplicata
               .DataPagto = dDataVencimento
               .Desconto = nValorDesconto
               .Juros = nJuros
               .ValorPago = nValorPago
               .obs = cSituacaoPrincipal
          End With
          dcDuplicataCliente.cl_Duplicata_Baixa.Add nSequenciaDuplicata, dDataVencimento, nJuros, nValorDesconto, nValorPago, cSituacaoPrincipal
          
       End If
    End If
    
    If Mid(Trim(clLinhasRelevantes(i)), 2, 13) Like "##-#######-##*" Then 'Iniciando nova duplicata'
        
        cCodigoDuplicata = Trim(Mid(clLinhasRelevantes(i), 1, 17))
        cParcela = Mid(clLinhasRelevantes(i), 19, 2)
        dDataEmissao = Mid(clLinhasRelevantes(i), 26, 8)
        dDataVencimento = Mid(clLinhasRelevantes(i), 35, 8)
        nValorTitulo = Mid(clLinhasRelevantes(i), 57, 10)
        cSituacaoLinha1Duplicata = Trim(Mid(clLinhasRelevantes(i), 79, 12))
        nValorRestante = IIf(Len(Trim(Mid(clLinhasRelevantes(i), 92, 10))) = 0, 0, Mid(clLinhasRelevantes(i), 92, 10))
        If cSituacaoLinha1Duplicata = "Aberto" Then
           Set dcDuplicataCliente = New Duplicata
        End If
        
        If cSituacaoLinha1Duplicata = "Bx Parcial" Then MsgBox "teste"
        
        With dcDuplicataCliente
             .Cliente = Replace(cCodigoCliente, "00.", "")
             .ClienteNome = cNomeCliente
             .Codigo = nSequenciaDuplicata
             .Emissao = dDataEmissao
             .Parcela = cParcela
             .Situacao = cSituacaoLinha1Duplicata
             .Titulo = cCodigoDuplicata
             .ValorDuplicata = nValorTitulo
             .Vencimento = dDataVencimento
             .ValorRestante = nValorRestante
        End With
        
        clDadosDuplicatas.Add dcDuplicataCliente
        cCodigoDuplicata = ""
        
        
        Set dcDuplicataCliente = New Duplicata
        
    End If
    
    
Next

PersistirDuplicataClientes clDadosDuplicatas

Debug.Print nTotalCliente
End Function

Function PersistirDuplicataClientes(clDadosDuplicatas As Collection)

Dim cStringSQL As String
Dim cSituacao As String
Dim nValorRestante As Currency
Dim dDuplicata As New Duplicata
Dim dDuplicata_Baixa As New Duplicata_Baixa
Dim nChavePrimariaDuplicataReceber As Integer
For i = 1 To clDadosDuplicatas.Count
    Set dDuplicata = clDadosDuplicatas(i)
    With dDuplicata
        Debug.Print "Processando Titulo " & .Titulo & " - " & .Cliente
         If dDuplicata.Situacao = "Liquidado" Then
            cSituacao = "Q"
         ElseIf dDuplicata.Situacao = "Bx Parcial" Then
             cSituacao = "A"
             
         Else
            cSituacao = "N"
            nValorRestante = .ValorRestante
         End If
    
        cStringSQL = "insert into areceber(titulo,digito,loja,codcliente,nome,valor,emissao,vencimento,situacao,valorrestante,dataresto,codigoorc_baixamultipla) values " & _
        "('" & .Titulo & "','" & .Parcela & "',1,'" & .Cliente & "','" & .ClienteNome & "'," & Replace(CStr(.ValorDuplicata), ",", ".") & ",'" & Format(.Emissao, "mm/dd/yy") & "','" & Format(.Vencimento, "mm/dd/yy") & "','" & cSituacao & "'," & Replace(CStr(nValorRestante), ",", ".") & ",'" & Format(.Vencimento, "mm/dd/yy") & "'," & i & ")"
        
        
        dDao.ExecutaSQL cStringSQL
        
        nChavePrimariaDuplicataReceber = dDao.GerarResultSet("select codigo from areceber where codigoorc_baixamultipla=" & i)!Codigo
        
        For j = 1 To dDuplicata.cl_Duplicata_Baixa.Count
            Set dDuplicata_Baixa = dDuplicata.cl_Duplicata_Baixa(j)
            cStringSQL = "insert into baixarec(codigo,titulo,digito,datapagamento,valorpago) values(" & nChavePrimariaDuplicataReceber & ",'" & dDuplicata.Titulo & "','" & dDuplicata.Parcela & "','" & Format(dDuplicata_Baixa.DataPagto, "mm/dd/yy") & "'," & Replace(CStr(dDuplicata_Baixa.ValorPago), ",", ".") & ") "
            dDao.ExecutaSQL cStringSQL
        Next
    
    End With
Next


End Function
Function PersistirClientes(nCodigoClienteMigracao As Integer, cNome As String)

If dDao.GerarResultSet("select 1 from clientes where codigo=" & nCodigoClienteMigracao).RecordCount = 0 Then
   dDao.ExecutaSQL "insert into clientes(loja,codigo,nome) values (1," & nCodigoClienteMigracao & ",'" & cNome & "')"
End If

End Function

Sub main()
    IniciarMigracao
End Sub
