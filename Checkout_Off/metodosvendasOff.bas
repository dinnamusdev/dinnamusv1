Attribute VB_Name = "Module3"
'Private brLocalizarUsuario As New FUNCOES_EXTRAS.IdentificarUsuarioOFF
'Private feFuncoesPesquisa As New FUNCOES_EXTRAS.ConsultasProdutoOFF

Function Checkout_LocalizarProduto(cTexto As String, nLoja As Integer, nTabelaPreco As Integer, bVendaSemEstoque As Boolean) As FUNCOES_EXTRAS.Produto
On Error GoTo assjdkas

Dim pProduto As New FUNCOES_EXTRAS.Produto

'Set pProduto = feFuncoesPesquisa.ConsultarProdutos(Checkout_Off_ConexaoAtiva, nLoja, cTexto, bVendaSemEstoque, nTabelaPreco)

Set Checkout_LocalizarProduto = pProduto

Exit Function
assjdkas:
MsgBox Err.Description

End Function

Function Checkout_LocalizarUsuario(nLoja As Integer, Optional cUsuario As String, Optional cSenha As String, Optional nCodigoUsuario As Integer) As ADODB.Recordset
On Error GoTo assjdkas

Set Checkout_LocalizarUsuario = Checkout_Off_GerarResultSet("select * from usuario where Loja_Trabalho=" & nLoja & IIf(Len(Trim(cUsuario)) > 0, " and sigla='" & cUsuario & "'", "") & IIf(Len(Trim(cSenha)) > 0, " and senha='" & cSenha & "'", "") & IIf(nCodigoUsuario > 0, " and codigo=" & nCodigoUsuario, ""))


Exit Function
assjdkas:
MsgBox Err.Description

End Function

Function Checkout_CarregarDadosCaixa(nCodigoLojaAtual As Integer, Optional nCodigoCaixaAtual As Integer, Optional nCodigoUsuarioAtual As Integer) As ADODB.Recordset
On Error GoTo skdjskjdk

Set Checkout_CarregarDadosCaixa = Checkout_Off_GerarResultSet("select caixas.*,usuario.Nome As NomeOperador from caixas inner join usuario on usuario.codigo=caixas.operadorcx where caixas.STATUS='A' AND caixas.loja=" & nCodigoLojaAtual & IIf(nCodigoCaixaAtual > 0, "and caixas.codigo=" & nCodigoCaixaAtual, "") & IIf(nCodigoUsuarioAtual > 0, "and caixas.operadorcx=" & nCodigoUsuarioAtual, ""))

Exit Function
skdjskjdk:
MsgBox Err.Description
End Function


Function Checkout_CarregarDadosLoja(nCodigoLojaAtual As Integer) As ADODB.Recordset
On Error GoTo skdjskjdk

Set Checkout_CarregarDadosLoja = Checkout_Off_GerarResultSet("select * from lojas where codigo=" & nCodigoLojaAtual)

Exit Function
skdjskjdk:
MsgBox Err.Description
End Function

Function Checkout_CarregarDadosCliente(nCodigoLojaAtual As Integer, nCodigoCliente As Integer) As ADODB.Recordset
On Error GoTo skdjskjdk

Set Checkout_CarregarDadosCliente = Checkout_Off_GerarResultSet("select * from clientes where loja=" & nCodigoLojaAtual & " and codigo=" & nCodigoCliente)

Exit Function
skdjskjdk:
MsgBox Err.Description
End Function

Public Function Checkout_VerificaAcesso(cNomeModulo As String, Optional nUsuario As Integer, Optional bIgnoraLogin As Boolean, Optional cMensagemFormId As String, Optional nCodigoLoja As Integer) As Integer
On Error GoTo dkjdfkjdf
     
       If vTipoUsuario = "Liberado" Then
          Checkout_VerificaAcesso = 1
          Exit Function
       End If
       
       If nCodigoLoja > 0 Then
          If Checkout_ConsultarAcessoDoUsuario(IIf(nUsuario = 0, Val(CodUsuario), nUsuario), cNomeModulo, nCodigoLoja) = 0 Then
             Checkout_VerificaAcesso = 0
             If Not bIgnoraLogin Then
                nUsuario = brLocalizarUsuario.IdentificarUsuarioDinnamuSOFF(Checkout_Off_ConexaoAtiva, cMensagemFormId)
                If nUsuario > 0 Then
                   If Checkout_ConsultarAcessoDoUsuario(IIf(nUsuario = 0, Val(CodUsuario), nUsuario), cNomeModulo, nCodigoLoja) > 0 Then
                      nUsuarioAutorizador = nUsuario
                      Checkout_VerificaAcesso = 1
                   End If
                End If
             End If

          Else
             Checkout_VerificaAcesso = 1
          End If
       End If
Exit Function
dkjdfkjdf:
MsgBox Err.Description

End Function

Private Function Checkout_ConsultarAcessoDoUsuario(nIdusuario As Integer, cNomeModulo As String, nLoja As Integer) As Integer
On Error GoTo ghghgsfd

Dim rstTmp As New ADODB.Recordset

Set rstTmp = Checkout_Off_GerarResultSet("select * from acessousuario where codusuario=" & nIdusuario & " and nomeopcao='" & Trim(cNomeModulo) & "' and acesso='S' and nivel like '" & nLoja & "%'")
          
Checkout_ConsultarAcessoDoUsuario = rstTmp.RecordCount
          
Exit Function
ghghgsfd:
MsgBox Err.Description

End Function

Function Checkout_Auditar(cModulo As String, cAcao As String) As Boolean
On Error GoTo dkjsdksj

Checkout_Off_ExecutarSQL "insert into auditoria (usuario,data,hora,modulo,acao) values " & _
                        "(" & CodUsuario & ",'" & Format(Date, "mm/dd/yy") & "','" & Time & "','" & cModulo & "','" & cAcao & "')"


Checkout_Auditar = True
Exit Function
dkjsdksj:
MsgBox Err.Description
Resume Next
End Function

Public Sub checkout_Carrega_Informacoes_ECF(vCodUsuarioCaixa As Integer, nCodigoLoja As Integer)
On Error GoTo Erro

Dim rstabrirCX As New ADODB.Recordset
Set rstabrirCX = Checkout_Off_GerarResultSet("select * from caixas where loja=" & nCodigoLoja & " AND Status='A' AND OperadorCX=" & vCodUsuarioCaixa)
If vCodUsuarioCaixa <> 0 Then
    With rstabrirCX
        If .RecordCount > 0 Then
            vECF = IIf(IsNull(!impressorafiscal), "", Trim(!impressorafiscal))
            cPorta = IIf(IsNull(!Porta), "", Trim(!Porta))
            ControleTEF = IIf(!AbilitarTEF = True, "S", "")
        End If
    End With
End If

Exit Sub
Erro:
MsgBox Err.Description
Resume Next
End Sub


