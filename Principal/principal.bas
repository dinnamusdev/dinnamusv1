Attribute VB_Name = "principal"

Function CadastroFilial_IncluirFilial_Acao(flFilial As Filial) As Boolean
On Error GoTo skdjskjd
Dim bPrimeiraFilial As Boolean

bPrimeiraFilial = CadastroFilial_VerSeEAPrimeiraFilial_SQL(flFilial)


If Not CadastroFilial_IncluirFilial_SQL(flFilial) Then Exit Function

flFilial.CodigoFilial = CadastroFilial_ConsultarCodigoFilial_SQL(flFilial)

If flFilial.CodigoFilial = -1 Then
   Exit Function
Else
'   flFilial.CodigoFilial = flFilial.CodigoFilial + 1
End If

If Not CadastroFilial_GerarEstoqueProdutos_Filial_SQL(flFilial, bPrimeiraFilial) Then Exit Function

If Not CadastroFilial_VincularCaixa_A_Filial_SQL(flFilial) Then Exit Function


CadastroFilial_IncluirFilial_Acao = True


Exit Function
skdjskjd:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "CadastroFilial_IncluirFilial_Acao", vbInformation
 
End Function

Function CadastroFilial_VerSeEAPrimeiraFilial_SQL(flFilial As Filial) As Boolean
On Error GoTo skdjskjd

If cnConexaoUniversal.Execute("Select count(*) TotalFilial from Filial where codigoloja=" & RetornarCodigoLojaMatriz(flFilial.CODIGOLOJA, cnConexaoUniversal))!TotalFilial = 0 Then CadastroFilial_VerSeEAPrimeiraFilial_SQL = True


Exit Function
skdjskjd:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "CadastroFilial_VerSeEAPrimeiraFilial_SQL", vbInformation

End Function
Function CadastroFilial_IncluirFilial_SQL(flFilial As Filial) As Boolean
On Error GoTo skdjskjd
Dim cmdCommandSQL As New ADODB.Command
Dim cStringSQL As String

cStringSQL = "insert into Filial (CodigoLoja,NomeFilial,LojaIntegracao,CaixaIntegracao) values " & _
                                         "(?,?,?,?)"

With cmdCommandSQL
     .ActiveConnection = cnConexaoUniversal
     .CommandType = adCmdText
     .CommandText = cStringSQL
'     .Parameters.Append .CreateParameter("CodigoFilial", adInteger, , 10, flFilial.CodigoFilial)
     .Parameters.Append .CreateParameter("CodigoLoja", adInteger, , 10, flFilial.CODIGOLOJA)
     .Parameters.Append .CreateParameter("NomeFilial", adVarChar, , 100, Left(flFilial.NomeFilial, 100))
     .Parameters.Append .CreateParameter("LojaIntegracao", adInteger, , 20, flFilial.LojaIntegracao)
     .Parameters.Append .CreateParameter("CaixaIntegracao", adInteger, , 20, flFilial.CaixaIntegracao)
     .Execute
End With

CadastroFilial_IncluirFilial_SQL = True

Exit Function
skdjskjd:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "CadastroFilial_IncluirFilial_SQL", vbInformation
 
End Function
Function CadastroFilial_GerarEstoqueProdutos_Filial_SQL(flFilial As Filial, bPrimeiraFilial As Boolean) As Boolean
On Error GoTo skdjskjd
Dim cmdCommandSQL As New ADODB.Command
Dim nCodigoFilial As Integer
nCodigoFilial = -1
Dim cStringSQL As String

cStringSQL = "insert into EstoqueFilial(CodigoLoja,CodigoFilial,CodigoProduto,Estoque ) " & _
             "select " & flFilial.CODIGOLOJA & " CodigoLoja," & flFilial.CodigoFilial & " CodigoFilial, itensgradeproduto.chaveunica CodigoProduto, " & IIf(bPrimeiraFilial, " itensgradeproduto.EstoqueInicial ", " 0 ") & "Estoque from itensgradeproduto inner join cadproduto on cadproduto.chaveunica=itensgradeproduto.codigo where cadproduto.loja=? and itensgradeproduto.jafeito='S'"
Dim nCodigoLojaMatriz As Integer
nCodigoLojaMatriz = RetornarCodigoLojaMatriz(flFilial.CODIGOLOJA, cnConexaoUniversal)
If nCodigoLojaMatriz > 0 Then
With cmdCommandSQL
     .ActiveConnection = cnConexaoUniversal
     .CommandType = adCmdText
     .CommandText = cStringSQL
     .Parameters.Append .CreateParameter("CodigoLoja", adInteger, , 10, nCodigoLojaMatriz)
     .Execute
End With
CadastroFilial_GerarEstoqueProdutos_Filial_SQL = True
End If
Exit Function
skdjskjd:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "CadastroFilial_GerarEstoqueProdutos_Filial_SQL", vbInformation
 
End Function
Function CadastroFilial_ConsultarCodigoFilial_SQL(flFilial As Filial) As Integer
On Error GoTo skdjskjd
Dim cmdCommandSQL As New ADODB.Command
Dim nCodigoFilial As Integer
nCodigoFilial = -1
Dim cStringSQL As String


cStringSQL = "select ?=max(CodigoFilial) from  Filial where CodigoLoja=?"

With cmdCommandSQL
     .ActiveConnection = cnConexaoUniversal
     .CommandType = adCmdText
     .CommandText = cStringSQL
     .Parameters.Append .CreateParameter("CodigoFilial", adInteger, adParamReturnValue)
     .Parameters.Append .CreateParameter("CodigoLoja", adInteger, , 10, flFilial.CODIGOLOJA)
     .Execute
     nCodigoFilial = IIf(IsNull(.Parameters(0).Value), 0, .Parameters(0).Value)
     
     
End With
CadastroFilial_ConsultarCodigoFilial_SQL = nCodigoFilial
 
Exit Function
skdjskjd:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "CadastroFilial_ConsultarCodigoFilial_SQL", vbInformation
 
End Function

 
Function CadastroFilial_VincularCaixa_A_Filial_SQL(flFilial As Filial) As Boolean
On Error GoTo skdjskjd
Dim cmdCommandSQL As New ADODB.Command
Dim cStringSQL As String
cStringSQL = "update caixas set filial=? where Codigo=?"
                                          
 
With cmdCommandSQL
     .ActiveConnection = cnConexaoUniversal
     .CommandType = adCmdText
     .CommandText = cStringSQL
     .Parameters.Append .CreateParameter("Filial", adInteger, , 10, flFilial.CodigoFilial)
     .Parameters.Append .CreateParameter("Codigo", adInteger, , 10, flFilial.CaixaIntegracao)
     .Execute
End With

CadastroFilial_VincularCaixa_A_Filial_SQL = True

Exit Function
skdjskjd:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "CadastroFilial_VincularCaixa_A_Filial_SQL", vbInformation
 
End Function


Function CadastroFilial_ExcluirFilial_ConsultarMovimentoFilial_SQL(flFilial As Filial) As Boolean
On Error GoTo skdjskjd

Dim cmdCommandSQL As New ADODB.Command
Dim nTotalRegistros As Integer
Dim cStringSQL As String

cStringSQL = "select ?=count(*) from  dadosmoviestoque  where loja=? and codigofilial=?"

With cmdCommandSQL
     .ActiveConnection = cnConexaoUniversal
     .CommandType = adCmdText
     .CommandText = cStringSQL
     .Parameters.Append .CreateParameter("TotalRegistros", adBigInt, adParamReturnValue)
     .Parameters.Append .CreateParameter("loja", adInteger, , 10, flFilial.CODIGOLOJA)
     .Parameters.Append .CreateParameter("CodigoFilial", adInteger, , 10, flFilial.CodigoFilial)
     .Execute
     nTotalRegistros = IIf(IsNull(.Parameters(0).Value), 0, .Parameters(0).Value)
     
End With

If nTotalRegistros = 0 Then
   CadastroFilial_ExcluirFilial_ConsultarMovimentoFilial_SQL = True
End If

Exit Function
skdjskjd:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 4) & "CadastroFilial_ExcluirFilial_ConsultarMovimentoFilial_SQL", vbInformation

End Function

Function CadastroFilial_ExcluirFilial_SQL(flFilial As Filial) As Boolean
On Error GoTo skdjskjd


Dim cmdCommandSQL As New ADODB.Command
Dim nTotalRegistros As Integer
Dim cStringSQL As String

cStringSQL = "delete from EstoqueFilial where CodigoLoja=? and codigofilial=? ; delete from Filial where CodigoLoja=? and CodigoFilial=?"

With cmdCommandSQL
     .ActiveConnection = cnConexaoUniversal
     .CommandType = adCmdText
     .CommandText = cStringSQL
     .Parameters.Append .CreateParameter("CodigoLoja", adInteger, , 10, flFilial.CODIGOLOJA)
     .Parameters.Append .CreateParameter("CodigoFilial", adInteger, , 10, flFilial.CodigoFilial)
     .Parameters.Append .CreateParameter("CodigoLoja", adInteger, , 10, flFilial.CODIGOLOJA)
     .Parameters.Append .CreateParameter("CodigoFilial", adInteger, , 10, flFilial.CodigoFilial)

     .Execute
           
End With

cStringSQL = "update caixas set filial=null where filial=" & flFilial.CodigoFilial

cnConexaoUniversal.Execute cStringSQL


CadastroFilial_ExcluirFilial_SQL = True

Exit Function
skdjskjd:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "CadastroFilial_ExcluirFilial_SQL", vbInformation
 
End Function


Function CadastroFilial_ExluirFilial_Acao(flFilial As Filial) As Boolean
On Error GoTo skdjskjd


If Not CadastroFilial_ExcluirFilial_SQL(flFilial) Then Exit Function

CadastroFilial_ExluirFilial_Acao = True

Exit Function
skdjskjd:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & Repli(vbCrLf, 4) & "CadastroFilial_ExluirFilial_Acao", vbInformation
 
End Function

