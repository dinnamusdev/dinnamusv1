Attribute VB_Name = "conexao_banco_sql"
Public Const cMensagemVendaNaoConcluida   As String = "Não foi possivel iniciar o processo de venda" & vbCrLf & vbCrLf & "Por favor Tente novamente. Caso o problema persista , entre em contato com o SUPORTE DINNAMUS"
Public Const cMensagemOSNAOConcluida   As String = "Não foi possivel iniciar o processamento da OS" & vbCrLf & vbCrLf & "Por favor Tente novamente. Caso o problema persista, entre em contato com o SUPORTE DINNAMUS"
Public Const cMensagemProcedimentoOK As String = "Procedimento realizado com sucesso !!!"
Public Const cMensagemProcedimentoNaoConcluido As String = "Procedimento não realizado . Favor tentar novamente"
Public Const cMensagemServidorBancoSemComunicacao As String = "Não foi possível estabelecer comunicação com o servidor de banco de dados!!!"
Public Const cMensagemContateOSuporte As String = "Tente novamente . Caso o problema persista ,contate o Suporte DTI"
Public Const cMensagemNaoAutorizado As String = "Operador não autorizado a realizar esta operação"
Public cnConexaoUniversal As New ADODB.Connection

 
Public Function InicializaConexao(cStringConn As String, Optional bNaoGerenciarTransacao As Boolean) As Boolean
On Error GoTo skdjskdks
 

If Not cnConexaoUniversal Is Nothing Then
   If cnConexaoUniversal.State = adStateClosed Then
      cnConexaoUniversal.CursorLocation = adUseClient
      cnConexaoUniversal.Open cStringConn
      cnConexaoUniversal.IsolationLevel = adXactSerializable
     If Not bNaoGerenciarTransacao Then
        cnConexaoUniversal.BeginTrans
      End If
   
   End If
End If


InicializaConexao = True

Exit Function
skdjskdks:
MsgBox Err.Description

End Function

Function TerminaConexao(Optional bForcaRollback As Boolean, Optional bNaoGerenciarTransacao As Boolean) As Boolean
On Error GoTo dfkjfkjd

Dim bEncontrouErros As Boolean

If Not cnConexaoUniversal Is Nothing Then
   If cnConexaoUniversal.State = adStateOpen Then
        With cnConexaoUniversal
             If Not bNaoGerenciarTransacao Then
                If .Errors.Count > 0 Or bForcaRollback Then
                   .RollbackTrans
                   bEncontrouErros = True
                Else
                   .CommitTrans
                End If
             End If
             .Close
        End With
        Set cnConexaoUniversal = Nothing
    End If
End If

If bEncontrouErros Then
   TerminaConexao = False
Else
   TerminaConexao = True
End If

Exit Function
dfkjfkjd:
MsgBox Err.Description


End Function


Function AbrirConexaoUniversal(Optional bNaoGerenciarTransacao As Boolean) As Boolean
On Error GoTo dkfjdkjfk

If Not InicializaConexao("FILE NAME=cnxdinnamus.cnx", bNaoGerenciarTransacao) Then Exit Function

AbrirConexaoUniversal = True
 
Exit Function
dkfjdkjfk:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "AbrirConexaoUniversal", vbInformation


End Function

Function FechaConexaoUniversal(Optional bRetornoAcao As Boolean, Optional bNaoGerenciaTransacao As Boolean) As Boolean
On Error GoTo skdjskd


If Not TerminaConexao(Not bRetornoAcao, bNaoGerenciaTransacao) Then Exit Function

FechaConexaoUniversal = True


Exit Function
skdjskd:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "FechaConexaoUniversal", vbInformation

End Function

Function RetornaPrecoVenda(nChaveunica As Currency, Optional cNomeTabelaPreco As String) As Currency
On Error GoTo sdjskdjsk
 
 
 Dim rst_preco As New ADODB.Recordset
 Dim conXXX As New ADODB.Connection
 Dim cStringSQL  As String
 
 
 cStringSQL = "SELECT     itenstabelapreco.precovenda FROM         Itenstabelapreco INNER JOIN " & _
              "Tabeladepreco ON Tabeladepreco.chaveunica = Itenstabelapreco.Codigo INNER JOIN " & _
              "itensgradeproduto ON Itenstabelapreco.Codigoproduto = itensgradeproduto.chaveunica INNER JOIN " & _
              "cadproduto ON itensgradeproduto.codigo = cadproduto.chaveunica " & _
              "Where itensgradeproduto.chaveunica=" & nChaveunica & " and tabeladepreco.descricao='" & cNomeTabelaPreco & "'"

If conXXX.State <> 1 Then
   conXXX.Open "FILE NAME=cnxdinnamus.cnx"
End If
Set rst_preco = ExecutaSQLRetornaRecordset(cStringSQL, conXXX)
 With rst_preco
      If .RecordCount > 0 Then
         RetornaPrecoVenda = IIf(IsNull(!precovenda) = True, 0, !precovenda)
      Else
        RetornaPrecoVenda = 0
      End If
 End With
conXXX.Close
Exit Function
sdjskdjsk:
MsgBox Err.Description
Resume Next
End Function

Function RetornaMensagemLoja2(nCodigoLoja As Integer) As Collection
On Error GoTo fdkjfdkj
Dim rstTemp As New ADODB.Recordset
Dim cnConn As New ADODB.Connection
Dim clRetorno As New Collection

cnConn.CursorLocation = adUseClient
cnConn.Open "FILE NAME=cnxdinnamus.cnx"


Set rstTemp = cnConn.Execute("select  isnull(mensagem,'') msg ,nome  from lojas where codigo=" & nCodigoLoja)
If rstTemp.RecordCount > 0 Then
   clRetorno.Add CStr(rstTemp!Msg), "Mensagem"
   clRetorno.Add CStr(rstTemp!Nome), "Loja"
   
End If
cnConn.Close

Set RetornaMensagemLoja2 = clRetorno


Exit Function
fdkjfdkj:
MsgBox Err.Description
Resume Next


End Function


Function RetornaMensagemLoja(nCodigoLoja As Integer) As String
On Error GoTo fdkjfdkj
Dim rstTemp As New ADODB.Recordset
Dim cnConn As New ADODB.Connection

cnConn.CursorLocation = adUseClient
cnConn.Open "FILE NAME=cnxdinnamus.cnx"

Set rstTemp = cnConn.Execute("select  rtrim(ltrim(isnull(mensagem,''))) + '|'+ nome  mensagem from lojas where codigo=" & nCodigoLoja)
If rstTemp.RecordCount > 0 Then
   RetornaMensagemLoja = rstTemp!mensagem
End If
cnConn.Close

Exit Function
fdkjfdkj:
MsgBox Err.Description
Resume Next


End Function
Function RetornaNomeLoja(nCodigoLoja As Integer) As String
On Error GoTo fdkjfdkj
Dim rstTemp As New ADODB.Recordset
Dim cnConn As New ADODB.Connection

cnConn.CursorLocation = adUseClient
cnConn.Open "FILE NAME=cnxdinnamus.cnx"

Set rstTemp = cnConn.Execute("select  nomefilial from filial where codigofilial=" & nCodigoLoja)
If rstTemp.RecordCount > 0 Then
   RetornaNomeLoja = rstTemp!NomeFilial
End If
cnConn.Close

Exit Function
fdkjfdkj:
MsgBox Err.Description
Resume Next


End Function

Function Consulta_Financeiras_Crystal(nTipo As Integer, dHoje As Date, nLoja As Integer) As String
On Error GoTo kfdjfdkjk

 
Dim cStringSQL As String

If nTipo = 1 Then

    cStringSQL = "{baixapag.datapagamento}=#" & _
                 Format(dHoje, "mm/dd/yy") & "# and {apagar.vencimento}=#" & Format(dHoje, "mm/dd/yy") & "# and " & _
                 "{apagar.loja}=" & nLoja
             
ElseIf nTipo = 2 Then
 
cStringSQL = "{baixapag.datapagamento}=#" & _
             Format(dHoje, "mm/dd/yy") & "# and {baixapag.datapagamento} >{apagar.vencimento} and " & _
             "{apagar.loja}=" & nLoja
             
ElseIf nTipo = 3 Then
 
cStringSQL = "{baixapag.datapagamento}=#" & _
             Format(dHoje, "mm/dd/yy") & "# and {baixapag.datapagamento} < {apagar.vencimento} and " & _
             "{apagar.loja}=" & nLoja
             
ElseIf nTipo = 4 Then
 
cStringSQL = "{apagar.vencimento}<#" & Format(dHoje, "mm/dd/yy") & "# and {apagar.situacao}<>'Q' and " & _
             "{apagar.loja}=" & nLoja

 
ElseIf nTipo = 5 Then

cStringSQL = "{apagar.vencimento}=#" & Format(dHoje, "mm/dd/yy") & "# and {apagar.situacao}<>'Q' and " & _
             "{apagar.loja}=" & nLoja

 
ElseIf nTipo = 6 Then

cStringSQL = "{apagar.vencimento}>#" & Format(dHoje, "mm/dd/yy") & "# and {apagar.situacao}<>'Q' and " & _
             "{apagar.loja}=" & nLoja

           
End If
 

Consulta_Financeiras_Crystal = cStringSQL

Exit Function
kfdjfdkjk:
MsgBox Err.Description
Resume Next

End Function

Function Consulta_Financeiras_Detalhada(nTipo As Integer, dHoje As Date, nLoja As Integer, cStringConexao As String) As ADODB.Recordset
On Error GoTo kfdjfdkjk

Dim cnConexao As New ADODB.Connection
Dim cStringSQL As String
Dim nPGEmDia As Currency: Dim nPGAntecipada As Currency: Dim nPGAtrasado As Currency
Dim nAbertoAtrasados As Currency: Dim nAbertoHoje As Currency: Dim nAbertoAVencer As Currency
Dim clValores As New Collection
cnConexao.CursorLocation = adUseClient
cnConexao.Open cStringConexao

If nTipo = 1 Then

cStringSQL = "SELECT apagar.titulo,apagar.nome,apagar.vencimento,apagar.valor,baixapag.datapagamento,baixapag.valorpago " & _
             "FROM apagar left outer join baixapag " & _
             "on apagar.codigo=baixapag.codigo where baixapag.datapagamento='" & _
             Format(dHoje, "mm/dd/yy") & "' and apagar.vencimento='" & Format(dHoje, "mm/dd/yy") & "' and " & _
             "apagar.loja=" & nLoja
             
ElseIf nTipo = 2 Then
 
cStringSQL = "SELECT apagar.titulo,apagar.nome,apagar.vencimento,apagar.valor,baixapag.datapagamento,baixapag.valorpago  " & _
             "FROM apagar left outer join baixapag " & _
             "on apagar.codigo=baixapag.codigo where baixapag.datapagamento='" & _
             Format(dHoje, "mm/dd/yy") & "' and baixapag.datapagamento >apagar.vencimento and " & _
             "apagar.loja=" & nLoja
             
ElseIf nTipo = 3 Then
 
cStringSQL = "SELECT apagar.titulo,apagar.nome,apagar.vencimento,apagar.valor,baixapag.datapagamento,baixapag.valorpago " & _
             "FROM apagar left outer join baixapag " & _
             "on apagar.codigo=baixapag.codigo where baixapag.datapagamento='" & _
             Format(dHoje, "mm/dd/yy") & "' and baixapag.datapagamento < apagar.vencimento and " & _
             "apagar.loja=" & nLoja
             
ElseIf nTipo = 4 Then
 
cStringSQL = "SELECT apagar.titulo,apagar.nome,apagar.vencimento,apagar.valor,baixapag.datapagamento,baixapag.valorpago " & _
             "FROM apagar left outer join baixapag " & _
             "on apagar.codigo=baixapag.codigo where " & _
             "apagar.vencimento<'" & Format(dHoje, "mm/dd/yy") & "' and situacao<>'Q' and " & _
             "apagar.loja=" & nLoja

 
ElseIf nTipo = 5 Then

cStringSQL = "SELECT apagar.titulo,apagar.nome,apagar.vencimento,apagar.valor,baixapag.datapagamento,baixapag.valorpago  " & _
             "FROM apagar left outer join baixapag " & _
             "on apagar.codigo=baixapag.codigo where " & _
             "apagar.vencimento='" & Format(dHoje, "mm/dd/yy") & "' and situacao<>'Q' and " & _
             "apagar.loja=" & nLoja

 
ElseIf nTipo = 6 Then

cStringSQL = "SELECT apagar.titulo,apagar.nome,apagar.vencimento,apagar.valor,baixapag.datapagamento,baixapag.valorpago  " & _
             "FROM apagar left outer join baixapag " & _
             "on apagar.codigo=baixapag.codigo where " & _
             "apagar.vencimento>'" & Format(dHoje, "mm/dd/yy") & "' and situacao<>'Q' and " & _
             "apagar.loja=" & nLoja

           
End If
 

Set Consulta_Financeiras_Detalhada = cnConexao.Execute(cStringSQL)

Exit Function
kfdjfdkjk:
MsgBox Err.Description
Resume Next

End Function

Function Consulta_Financeiras_DetalhadaCheques(nTipo As Integer, dHoje As Date, nLoja As Integer, cStringConexao As String) As ADODB.Recordset
On Error GoTo kfdjfdkjk

Dim cnConexao As New ADODB.Connection
Dim cStringSQL As String
Dim nPGEmDia As Currency: Dim nPGAntecipada As Currency: Dim nPGAtrasado As Currency
Dim nAbertoAtrasados As Currency: Dim nAbertoHoje As Currency: Dim nAbertoAVencer As Currency
Dim clValores As New Collection
cnConexao.CursorLocation = adUseClient
cnConexao.Open cStringConexao

If nTipo = 4 Then
 
    cStringSQL = "SELECT * from cheques  " & _
             "where ISNULL(cheques.REGISTRO_EXCLUIDO,0) = 0 and codsituacao=0 and datamov<'" & Format(dHoje, "mm/dd/yy") & "' and loja=" & nLoja
             
 
ElseIf nTipo = 5 Then

       cStringSQL = "SELECT * from cheques " & _
                    "where ISNULL(cheques.REGISTRO_EXCLUIDO,0) = 0 and codsituacao=0 and datamov='" & Format(dHoje, "mm/dd/yy") & "' and loja=" & nLoja
ElseIf nTipo = 7 Then
     
       cStringSQL = "SELECT * from cheques where ISNULL(cheques.REGISTRO_EXCLUIDO,0) = 0 and datamov='" & Format(dHoje, "mm/dd/yy") & "' and loja=" & nLoja
 
ElseIf nTipo = 6 Then

        cStringSQL = "SELECT * from cheques  " & _
                     "where ISNULL(cheques.REGISTRO_EXCLUIDO,0) = 0 and codsituacao=1 and datamov='" & Format(dHoje, "mm/dd/yy") & "' and loja=" & nLoja
             
           
End If
 

Set Consulta_Financeiras_DetalhadaCheques = cnConexao.Execute(cStringSQL)

Exit Function
kfdjfdkjk:
MsgBox Err.Description
Resume Next

End Function

Function Consulta_Financeiras_DetalhadaCheques_Crystal(nTipo As Integer, dHoje As Date, nLoja As Integer) As String
On Error GoTo kfdjfdkjk

 
Dim cStringSQL As String

If nTipo = 4 Then
 
    cStringSQL = "{cheques.codsituacao}='0' and {cheques.datamov}<#" & Format(dHoje, "mm/dd/yy") & "# and {cheques.loja}=" & nLoja
             
 
ElseIf nTipo = 5 Then

       cStringSQL = "{cheques.codsituacao}='0' and {cheques.datamov}=#" & Format(dHoje, "mm/dd/yy") & "# and {cheques.loja}=" & nLoja
ElseIf nTipo = 7 Then
     
       cStringSQL = "{cheques.datamov}=#" & Format(dHoje, "mm/dd/yy") & "# and {cheques.loja}=" & nLoja
 
ElseIf nTipo = 6 Then

        cStringSQL = "{cheques.codsituacao}='1'  and {cheques.datamov}=#" & Format(dHoje, "mm/dd/yy") & "# and {cheques.loja}=" & nLoja
             
           
End If
 

Consulta_Financeiras_DetalhadaCheques_Crystal = cStringSQL

Exit Function
kfdjfdkjk:
MsgBox Err.Description
Resume Next

End Function



Function Consulta_Financeiras(dHoje As Date, nLoja As Integer, cStringConexao As String) As Collection
On Error GoTo kfdjfdkjk

Dim cnConexao As New ADODB.Connection
Dim cStringSQL As String
Dim nPGEmDia As Currency: Dim nPGAntecipada As Currency: Dim nPGAtrasado As Currency
Dim nAbertoAtrasados As Currency: Dim nAbertoHoje As Currency: Dim nAbertoAVencer As Currency
Dim clValores As New Collection
cnConexao.CursorLocation = adUseClient
cnConexao.Open cStringConexao

cStringSQL = "SELECT case when sum(apagar.valor) is null then 0 else sum(apagar.valor) end " & _
             "ValorPagoHoje  FROM apagar left outer join baixapag " & _
             "on apagar.codigo=baixapag.codigo where baixapag.datapagamento='" & _
             Format(dHoje, "mm/dd/yy") & "' and apagar.vencimento='" & Format(dHoje, "mm/dd/yy") & "' and " & _
             "apagar.loja=" & nLoja

nPGEmDia = cnConexao.Execute(cStringSQL)!ValorPagoHoje

cStringSQL = "SELECT case when sum(apagar.valor) is null then 0 else sum(apagar.valor) end " & _
             "ValorPagoAtrasado  FROM apagar left outer join baixapag " & _
             "on apagar.codigo=baixapag.codigo where baixapag.datapagamento='" & _
             Format(dHoje, "mm/dd/yy") & "' and baixapag.datapagamento >apagar.vencimento and " & _
             "apagar.loja=" & nLoja

nPGAtrasado = cnConexao.Execute(cStringSQL)!ValorPagoAtrasado

cStringSQL = "SELECT case when sum(apagar.valor) is null then 0 else sum(apagar.valor) end " & _
             "ValorPagoAntecipado  FROM apagar left outer join baixapag " & _
             "on apagar.codigo=baixapag.codigo where baixapag.datapagamento='" & _
             Format(dHoje, "mm/dd/yy") & "' and baixapag.datapagamento < apagar.vencimento and " & _
             "apagar.loja=" & nLoja

nPGAntecipada = cnConexao.Execute(cStringSQL)!ValorPagoAntecipado


cStringSQL = "SELECT case when sum(apagar.valor) is null then 0 else sum(apagar.valor) end " & _
             "ValorAbertoAtrasado  FROM apagar left outer join baixapag " & _
             "on apagar.codigo=baixapag.codigo where " & _
             "apagar.vencimento<'" & Format(dHoje, "mm/dd/yy") & "' and situacao<>'Q' and " & _
             "apagar.loja=" & nLoja

nAbertoAtrasados = cnConexao.Execute(cStringSQL)!ValorAbertoAtrasado

cStringSQL = "SELECT case when sum(apagar.valor) is null then 0 else sum(apagar.valor) end " & _
             "ValorAbertoHoje  FROM apagar left outer join baixapag " & _
             "on apagar.codigo=baixapag.codigo where " & _
             "apagar.vencimento='" & Format(dHoje, "mm/dd/yy") & "' and situacao<>'Q' and " & _
             "apagar.loja=" & nLoja

nAbertoHoje = cnConexao.Execute(cStringSQL)!ValorAbertoHoje

cStringSQL = "SELECT case when sum(apagar.valor) is null then 0 else sum(apagar.valor) end " & _
             "ValorAbertoAVencer  FROM apagar left outer join baixapag " & _
             "on apagar.codigo=baixapag.codigo where " & _
             "apagar.vencimento>'" & Format(dHoje, "mm/dd/yy") & "' and situacao<>'Q' and " & _
             "apagar.loja=" & nLoja

nAbertoAVencer = cnConexao.Execute(cStringSQL)!ValorAbertoAVencer

clValores.Add nPGEmDia
clValores.Add nPGAntecipada
clValores.Add nPGAtrasado
clValores.Add nAbertoAtrasados
clValores.Add nAbertoHoje
clValores.Add nAbertoAVencer

cnConexao.Close

Set cnConexao = Nothing

Set Consulta_Financeiras = clValores

Exit Function
kfdjfdkjk:
MsgBox Err.Description
Resume Next

End Function
Function DiaDocumentos_Aberto(dDataInicial As Date, dDataFinal As Date, nLoja As Integer, cStringCon As String) As ADODB.Recordset
On Error GoTo dfkdfdkjk

Dim cStringSQL As String
Dim rstDocumentoAberto As New ADODB.Recordset
Dim cnConexao As New ADODB.Connection
cnConexao.CursorLocation = adUseClient
cnConexao.Open cStringCon

cStringSQL = "SELECT vencimento " & _
             "vencimento  FROM apagar left outer join baixapag " & _
             "on apagar.codigo=baixapag.codigo where " & _
             "apagar.vencimento>='" & Format(dDataInicial, "mm/dd/yyyy") & "' and " & _
             "apagar.vencimento<='" & Format(dDataFinal, "mm/dd/yyyy") & "' and situacao<>'Q' and " & _
             "apagar.loja=" & nLoja & " " & _
             "group by apagar.vencimento"

Set rstDocumentoAberto = cnConexao.Execute(cStringSQL)

Set DiaDocumentos_Aberto = rstDocumentoAberto

Exit Function

dfkdfdkjk:
MsgBox Err.Description
Resume Next

End Function
Function DiaDocumentos_Aberto_Cheques(dDataInicial As Date, dDataFinal As Date, nLoja As Integer, cStringCon As String) As ADODB.Recordset
On Error GoTo dfkdfdkjk

Dim cStringSQL As String
Dim rstDocumentoAberto As New ADODB.Recordset
Dim cnConexao As New ADODB.Connection
cnConexao.CursorLocation = adUseClient
cnConexao.Open cStringCon

cStringSQL = "SELECT datamov " & _
             "vencimento  FROM cheques  where ISNULL(cheques.REGISTRO_EXCLUIDO,0) = 0 and " & _
             "cheques.datamov>='" & Format(dDataInicial, "mm/dd/yyyy") & "' and " & _
             "cheques.datamov<='" & Format(dDataFinal, "mm/dd/yyyy") & "' and codsituacao=0 and " & _
             "cheques.loja=" & nLoja & " " & _
             "group by cheques.datamov "

Set rstDocumentoAberto = cnConexao.Execute(cStringSQL)

Set DiaDocumentos_Aberto_Cheques = rstDocumentoAberto

Exit Function

dfkdfdkjk:
MsgBox Err.Description
Resume Next

End Function


Function ConsultaFinanceira_Cheques(dData As Date, nLoja As Integer, cStringConn As String) As Collection

On Error GoTo djkfdkjk
Dim clValoresCheques As New Collection
Dim cnConexaoSQL As New ADODB.Connection
Dim cStringSQL As String
Dim nValor As Currency
cnConexaoSQL.CursorLocation = adUseClient
cnConexaoSQL.Open cStringConn
'A depositar no dia
cStringSQL = "select   case when sum(cheques.valor) is null then 0 else sum(cheques.valor) end ValorChequesDia from cheques  inner join movisituch on movisituch.num=cheques.chaveid where ISNULL(cheques.REGISTRO_EXCLUIDO,0) = 0 and codsituacao=0 and datamov='" & Format(dData, "mm/dd/yy") & "' and loja=" & nLoja

nValor = cnConexaoSQL.Execute(cStringSQL)!ValorChequesDia

clValoresCheques.Add nValor

'A depositar atrasado
cStringSQL = "select   case when sum(cheques.valor) is null then 0 else sum(cheques.valor) end ValorChequesDepAtrasados from cheques  inner join movisituch on movisituch.num=cheques.chaveid where ISNULL(cheques.REGISTRO_EXCLUIDO,0) = 0 and codsituacao=0 and datamov<'" & Format(dData, "mm/dd/yy") & "' and loja=" & nLoja

nValor = cnConexaoSQL.Execute(cStringSQL)!ValorChequesDepAtrasados

clValoresCheques.Add nValor

'Depositados
cStringSQL = "select  case when sum(cheques.valor) is null then 0 else sum(cheques.valor) end ValorChequesDepositados from cheques  inner join movisituch on movisituch.num=cheques.chaveid where ISNULL(cheques.REGISTRO_EXCLUIDO,0) = 0 and cheques.codsituacao=1 and cheques.codsituacao=movisituch.codsituacao1 and datamov='" & Format(dData, "mm/dd/yy") & "' and cheques.loja=" & nLoja

nValor = cnConexaoSQL.Execute(cStringSQL)!ValorChequesDepositados

clValoresCheques.Add nValor

cnConexaoSQL.Close

Set cnConexaoSQL = Nothing

Set ConsultaFinanceira_Cheques = clValoresCheques

Exit Function
djkfdkjk:
MsgBox Err.Description & "-ChequesADepositarAtrasados"


End Function


Function AjustaComissoes_Conexao(cStringConexao As String) As Boolean
On Error GoTo skdjskj
Dim bRetornoAcao As Boolean
If Not InicializaConexao(cStringConexao) Then Exit Function

bRetornoAcao = AjustaComissoes_Conexao_Acao()

If Not TerminaConexao(Not bRetornoAcao) Then Exit Function

AjustaComissoes_Conexao = True

Exit Function
skdjskj:
MsgBox Err.Description

End Function

Function AjustaComissoes_Conexao_Acao() As Boolean
On Error GoTo kdjskdjsk

If Not AjustaComissoes_Conexao_SQL() Then Exit Function

AjustaComissoes_Conexao_Acao = True

Exit Function
kdjskdjsk:
MsgBox Err.Description

End Function
Function AjustaComissoes_Conexao_SQL() As Boolean
On Error GoTo sdkjskjdsk
Dim cStringSQL As String

Dim rst_ListaDeOS As New ADODB.Recordset

Set rst_ListaDeOS = cnConexaoUniversal.Execute("select  distinct codigo from atendimento where situacao ='Concluido' or situacao='Entregue' order by codigo")
With rst_ListaDeOS
    If .RecordCount > 0 Then
       .MoveFirst
       While Not .EOF
       
                  If Not AtendimentoServicos.CalculaComissaoServico(!Codigo, 1, True) Then Exit Function
                  
                  If Not AtendimentoServicos.CalculaComissaoServico(!Codigo, 2, True) Then Exit Function
                 .MoveNext
       Wend
    End If
    
    
End With

AjustaComissoes_Conexao_SQL = True

Exit Function
sdkjskjdsk:
MsgBox Err.Description & "-" & cStringSQL & vbCrLf & vbCrLf & cMensagemContateOSuporte

End Function




Function ExecutaSQLRetornaRecordset(cString As String, cnConnection As ADODB.Connection) As ADODB.Recordset
On Error GoTo sdkjsdksjk

Dim tmp_recordset As New ADODB.Recordset

tmp_recordset.CursorLocation = adUseClient
tmp_recordset.Open cString, cnConnection, adOpenDynamic, adLockPessimistic


Set ExecutaSQLRetornaRecordset = tmp_recordset



Exit Function
sdkjsdksjk:
MsgBox Err.Description
Resume Next
End Function

