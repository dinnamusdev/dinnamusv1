Attribute VB_Name = "funcoes_caixa"
Public nCaixaSelecionadoRetirada As Integer
Public cContaCaixaSelecionadaRetirada As String
Public cDescContaCaixaSelecionadaRetirada As String
Function Caixa_VerificarSeExisteCaixasAbertos(nLoja As Integer) As Boolean
On Error GoTo sdkjskjd

Dim cStringSQL As String

AbrirConexaoUniversal

cStringSQL = "select count(*) TotalCaixa from caixas inner join usuario on usuario.codigo=caixas.operadorcx " & _
             "where caixas.status='A' and caixas.loja=" & nLoja

If cnConexaoUniversal.Execute(cStringSQL)!TotalCaixa > 0 Then Caixa_VerificarSeExisteCaixasAbertos = True

FechaConexaoUniversal True

Exit Function
sdkjskjd:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Caixa_VerificarSeExisteCaixasAbertos", vbInformation

End Function

Function Caixa_ListaValoresDinheiro_Acao(nLoja As Integer) As clValoresCaixa
On Error GoTo sdkjskjd

Dim cStringSQL As String
Dim rstTmp_ListaDeCaixasAbertos As New ADODB.Recordset
Dim nValorDinheiro As Currency
Dim clValoresCaixasAbertos As New clValoresCaixa


cStringSQL = "select caixas.codigo CodCaixa ,caixas.nome NomeCaixa , usuario.nome NomeOperador , " & _
             "caixas.controlecx ,caixas.OperadorCx CodOperadorCaixa from caixas inner join usuario on usuario.codigo=caixas.operadorcx " & _
             "where caixas.status='A' and caixas.loja=" & nLoja

Set rstTmp_ListaDeCaixasAbertos = cnConexaoUniversal.Execute(cStringSQL)

With rstTmp_ListaDeCaixasAbertos
     If .RecordCount = 0 Then Exit Function
     .MoveFirst
      
     While Not .EOF
               nValorDinheiro = Caixa_ValorAbertura_Dinheiro(!ControleCx) + _
                               Caixa_ValorReforco_Dinheiro(!ControleCx) - _
                               Caixa_ValorSangria_Dinheiro(!ControleCx) + _
                               Caixa_ValorVenda_Dinheiro(!ControleCx)
               clValoresCaixasAbertos.Add !CODCAIXA, !NomeCaixa, !NomeOperador, !ControleCx, nValorDinheiro, !CodOperadorCaixa
               
               .MoveNext
     Wend
End With

Set Caixa_ListaValoresDinheiro_Acao = clValoresCaixasAbertos


Exit Function
sdkjskjd:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Caixa_ListaValoresDinheiro_Acao", vbInformation

End Function

Function Caixa_ValorAbertura_Dinheiro(cControleCX As String) As Currency
On Error GoTo kdjdfkj

Dim cStringSQL As String
Dim nValorABertura As Currency
cStringSQL = "select CASE WHEN sum(valor) IS NULL THEN 0 ELSE SUM(VALOR) END as TotalAbertura from caixa where conta='1.1' and tipo='Entrada' and inicio='S' and ControleCx='" & cControleCX & "'"

nValorABertura = cnConexaoUniversal.Execute(cStringSQL)!TotalAbertura

Caixa_ValorAbertura_Dinheiro = nValorABertura


Exit Function
kdjdfkj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & cStringSQL & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "Caixa_ValorAbertura_Dinheiro", vbInformation

End Function

Function Caixa_ValorSangria_Dinheiro(cControleCX As String) As Currency
On Error GoTo kdjdfkj

Dim cStringSQL As String
Dim nValorSangria As Currency
cStringSQL = "select CASE WHEN sum(valor) IS NULL THEN 0 ELSE SUM(VALOR) END as TotalSangria from caixa WHERE conta NOT LIKE '1%' AND tipo = 'Saída' AND INICIO = 'P' and ControleCx='" & cControleCX & "'"

nValorSangria = cnConexaoUniversal.Execute(cStringSQL)!TotalSangria

Caixa_ValorSangria_Dinheiro = nValorSangria


Exit Function
kdjdfkj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Caixa_ValorSangria_Dinheiro", vbInformation

End Function

Function Caixa_ValorReforco_Dinheiro(cControleCX As String) As Currency
On Error GoTo kdjdfkj

Dim cStringSQL As String
Dim nValorReforco As Currency
cStringSQL = "select CASE WHEN sum(valor) IS NULL THEN 0 ELSE SUM(VALOR) END as TotalReforco from caixa WHERE conta NOT LIKE '1%' AND tipo = 'Entrada' AND INICIO = 'P' and ControleCx='" & cControleCX & "'"

nValorReforco = cnConexaoUniversal.Execute(cStringSQL)!TotalReforco

Caixa_ValorReforco_Dinheiro = nValorReforco


Exit Function
kdjdfkj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Caixa_ValorReforco_Dinheiro", vbInformation

End Function

Function Caixa_ValorVenda_Dinheiro(cControleCX As String) As Currency
On Error GoTo kdjdfkj

Dim cStringSQL As String
Dim nValorVendaDinheiro As Currency
cStringSQL = "select CASE WHEN sum(valor) IS NULL THEN 0 ELSE SUM(VALOR) END as TotalVendaDinheiro from caixa where conta='1.1' and tipo='Entrada' and inicio='P' and ControleCx='" & cControleCX & "'"

nValorVendaDinheiro = cnConexaoUniversal.Execute(cStringSQL)!TotalVendaDinheiro

Caixa_ValorVenda_Dinheiro = nValorVendaDinheiro


Exit Function
kdjdfkj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Caixa_ValorVenda_Dinheiro", vbInformation
 
End Function




 
