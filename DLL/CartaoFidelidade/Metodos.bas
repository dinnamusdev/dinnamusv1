Attribute VB_Name = "Module2"
Private cnTmp As New ADODB.Connection
Public cCodigoCartaoFidelidadeConsultar As String
Public clRetornoCartaoFidelidade As New Collection
Public vTipoUsuario As String
Public cNomeFormCartao As String
Public nUsuarioAutorizador As Integer
Public brMetodosDeNegocio As New FUNCOES_EXTRAS.MetodosDeNegocio
Public CodUsuario As String
Public nLoja As Integer
Public dDao As New DAO_DinnamuS.Conexao
Private clCamposBusca As New Collection
Dim cStringSQL As String
Dim cStringComplementar As String
Dim rstTmp As New ADODB.Recordset
Dim cCliente As New Cliente
Dim cDependente As New Cliente

Function ConsultarClienteRapida(cCampo As String, cConteudoBusca As String, Optional nCodigoCliente As Double) As Cliente
Set ConsultarClienteRapida = ConsultarCliente(cCampo, cConteudoBusca, nCodigoCliente)
End Function
Function ConsultarCliente(cCampo As String, cConteudoBusca As String, Optional nCodigoCliente As Double) As Cliente
On Error GoTo sdjskjk
 

cStringSQL = "select * from clientes where "
 
If cCampo = "CPF" Then
   cStringComplementar = "replace(replace(" & getCamposBusca().Item(cCampo) & ",'.',''),'-','')='" & Replace(Replace(cConteudoBusca, ".", ""), "-", "") & "'"
Else
   cStringComplementar = getCamposBusca().Item(cCampo) & "='" & cConteudoBusca & "'"
End If
 
cStringComplementar = cStringComplementar & IIf(nCodigoCliente > 0, " AND codigo<>" & nCodigoCliente, "")
 
Set rstTmp = getDAO.GerarResultSet(cStringSQL & cStringComplementar)

With rstTmp
     If .RecordCount > 0 Then
        Set cCliente = New Cliente
        cCliente.Codigo = !Codigo
        cCliente.Nome = !Nome
        cCliente.StatusCartao = IIf(IsNull(!StatusCartao), 0, !StatusCartao)
        cCliente.cartaofidelidade = IIf(IsNull(!cartaofidelidade), "", !cartaofidelidade)
        cCliente.ObsStatusCartao = IIf(IsNull(!ObsStatusCartao), "", !ObsStatusCartao)
        cCliente.Pontuacao = IIf(IsNull(!Pontuacao), 0, !Pontuacao)
        cCliente.CPF = IIf(IsNull(!CPF), "", !CPF)
        cCliente.RG = IIf(IsNull(!RG), "", !RG)
        cCliente.Endereco = IIf(IsNull(!Endereco), "", !Endereco)
        cCliente.Cidade = IIf(IsNull(!Cidade), "", !Cidade)
        cCliente.Bairro = IIf(IsNull(!Bairro), "", !Bairro)
        cCliente.Cep = IIf(IsNull(!Cep), "", !Cep)
        cCliente.Fone = IIf(IsNull(!fone1), "", !fone1)
        cCliente.Celular = IIf(IsNull(!Celular), "", !Celular)
        cCliente.DataAniversario = IIf(IsNull(!nasc), CDate("01/01/01"), !nasc)
        cCliente.ChaveUnica = !idunico
        cCliente.CodigoClienteResp = IIf(IsNull(!CodigoClienteResp), 0, !CodigoClienteResp)
        cCliente.Senha = IIf(IsNull(!Senha), 0, !Senha)
     Else
        Set cCliente = New Cliente
     End If
End With

Set ConsultarCliente = cCliente

Exit Function
sdjskjk:
MsgBox Err.Description

End Function

Function ConsultarDependente(cCampo As String, cConteudoBusca As String, Optional nCodigoCliente As Double) As Cliente
On Error GoTo sdjskjk
 

cStringSQL = "select * from clientes where "
 
If cCampo = "CPF" Then
   cStringComplementar = "replace(replace(" & getCamposBusca().Item(cCampo) & ",'.',''),'-','')='" & Replace(Replace(cConteudoBusca, ".", ""), "-", "") & "'"
Else
   cStringComplementar = getCamposBusca().Item(cCampo) & "='" & cConteudoBusca & "'"
End If
 
cStringComplementar = cStringComplementar & IIf(nCodigoCliente > 0, " AND codigo<>" & nCodigoCliente, "")
 
Set rstTmp = getDAO.GerarResultSet(cStringSQL & cStringComplementar)

With rstTmp
     If .RecordCount > 0 Then
        Set cDependente = New Cliente
        cDependente.Codigo = !Codigo
        cDependente.Nome = !Nome
        cDependente.StatusCartao = IIf(IsNull(!StatusCartao), 0, !StatusCartao)
        cDependente.cartaofidelidade = IIf(IsNull(!cartaofidelidade), "", !cartaofidelidade)
        cDependente.ObsStatusCartao = IIf(IsNull(!ObsStatusCartao), "", !ObsStatusCartao)
        cDependente.Pontuacao = IIf(IsNull(!Pontuacao), 0, !Pontuacao)
        cDependente.CPF = IIf(IsNull(!CPF), "", !CPF)
        cDependente.RG = IIf(IsNull(!RG), "", !RG)
        cDependente.Endereco = IIf(IsNull(!Endereco), "", !Endereco)
        cDependente.Cidade = IIf(IsNull(!Cidade), "", !Cidade)
        cDependente.Bairro = IIf(IsNull(!Bairro), "", !Bairro)
        cDependente.Cep = IIf(IsNull(!Cep), "", !Cep)
        cDependente.Fone = IIf(IsNull(!fone1), "", !fone1)
        cDependente.Celular = IIf(IsNull(!Celular), "", !Celular)
        cDependente.DataAniversario = IIf(IsNull(!nasc), CDate("01/01/01"), !nasc)
        cDependente.ChaveUnica = !idunico
        cDependente.CodigoClienteResp = IIf(IsNull(!CodigoClienteResp), 0, !CodigoClienteResp)
        cDependente.Senha = IIf(IsNull(!Senha), 0, !Senha)
     Else
        Set cDependente = New Cliente
     End If
End With

Set ConsultarDependente = cDependente

Exit Function
sdjskjk:
MsgBox Err.Description

End Function


Public Property Get getCamposBusca() As Collection
On Error GoTo sdjskjk

If clCamposBusca.Count = 0 Then
   clCamposBusca.Add "CartaoFidelidade", "Número Cartão"
   clCamposBusca.Add "CPF", "CPF"
   clCamposBusca.Add "Codigo", "Código"
   clCamposBusca.Add "rg", "RG"
   clCamposBusca.Add "codigoclienteresp", "codigoclienteresp"
End If

Set getCamposBusca = clCamposBusca

Exit Sub
sdjskjk:
MsgBox Err.Description

End Property


Public Function VerificaAcesso(cNomeModulo As String, Optional nUsuario As Integer, Optional bIgnoraLogin As Boolean, Optional cMensagemFormId As String) As Integer
On Error GoTo dkjdfkjdf
     
       If vTipoUsuario = "Liberado" Then
          VerificaAcesso = 1
          Exit Function
       End If
       
       If nLoja > 0 Then
          If ConsultarAcessoDoUsuario(IIf(nUsuario = 0, Val(CodUsuario), nUsuario), cNomeModulo, nLoja) = 0 Then
             VerificaAcesso = 0
             If Not bIgnoraLogin Then
                nUsuario = brMetodosDeNegocio.IdentificarUsuarioDinnamuS(cMensagemFormId)
                If nUsuario > 0 Then
                   If ConsultarAcessoDoUsuario(IIf(nUsuario = 0, Val(CodUsuario), nUsuario), cNomeModulo, nLoja) > 0 Then
                      nUsuarioAutorizador = nUsuario
                      VerificaAcesso = 1
                   End If
                End If
             End If

          Else
             VerificaAcesso = 1
          End If
       End If
Exit Function
dkjdfkjdf:
MsgBox Err.Description
Resume Next

End Function
Function ConsultarAcessoDoUsuario(nIdusuario As Integer, cNomeModulo As String, nLoja As Integer) As Integer
On Error GoTo ghghgsfd
Dim rstTmp As New ADODB.Recordset

Set rstTmp = getDAO.GerarResultSet("select * from acessousuario where codusuario=" & nIdusuario & " and nomeopcao='" & Trim(cNomeModulo) & "' and acesso='S' and nivel like '" & nLoja & "%'")

          
ConsultarAcessoDoUsuario = rstTmp.RecordCount
          
Exit Function
ghghgsfd:
MsgBox Err.Description

End Function
Function getDAO() As DAO_DinnamuS.Conexao
On Error GoTo askdajs

If dDao.GetObjetoConexao.State = adStateClosed Then
   dDao.AbrirConexaoUniversal True
End If

Set getDAO = dDao

Exit Function
askdajs:
MsgBox Err.Description
End Function


Function setDAO(dDaoExterna As DAO_DinnamuS.Conexao)

On Error GoTo askdajs

Set dDao = dDaoExterna

Exit Function
askdajs:
MsgBox Err.Description
End Function


Function DadosLojas(nCodigoLojas As Integer) As ADODB.Recordset
On Error GoTo sdkjskdjsk
Dim rstTmpLojas As New ADODB.Recordset

Set rstTmpLojas = dDao.GerarResultSet("select * from lojas where codigo=" & nCodigoLojas)

Set DadosLojas = rstTmpLojas

Exit Function
sdkjskdjsk:
MsgBox Err.Description
End Function


Function GerarNovoCodigoTabela(cStringCNX As String, cNomeTabela As String, Optional bTirarCodigoLoja As Boolean) As Double
On Error GoTo asdahsdjsah

Dim cnCommand As New ADODB.Command

If cnTmp.State = adStateClosed Then
   cnTmp.Open cStringCNX
End If

With cnCommand
    Set .ActiveConnection = cnTmp
    .Parameters.Append .CreateParameter("@cNomeTabela", adVarChar, adParamInput, 100, cNomeTabela)
    .Parameters.Append .CreateParameter("@nValor", adBigInt, adParamOutput, 0)
    .CommandText = "NovoCodigoTabela"
    .CommandType = adCmdStoredProc
    .Execute
End With

If UCase(cNomeTabela) = "DADOSORC" Then
   Debug.Print "SEQUENCIA : " & vCodigoLoja & cnCommand.Parameters("@nValor").Value
End If

GerarNovoCodigoTabela = IIf(Not bTirarCodigoLoja, vCodigoLoja & IIf(Len(Trim(CStr(vCodigoLoja))) = 1, "0", ""), "") & cnCommand.Parameters("@nValor").Value

Exit Function
asdahsdjsah:
MsgBox Err.Description

End Function

Function SetarColecaoRetornoBusca(clRetornoCartaoFidelidade As Collection, clCliente As Cliente) As Collection
On Error GoTo dfkjdkfj
Dim cDadosDep As String
Dim cSenhaDep As String
If clCliente.CodigoClienteResp > 0 Then
   cDadosDep = "( " & cCliente.cartaofidelidade & " ) - " & cCliente.Nome
   cSenhaDep = cCliente.Senha
   Set cCliente = ConsultarCliente("Código", cCliente.CodigoClienteResp)
   cCliente.Senha = cSenhaDep
End If
clRetornoCartaoFidelidade.Add "Venda", "Tipo"
clRetornoCartaoFidelidade.Add cCliente.Codigo, "Codigo"
clRetornoCartaoFidelidade.Add cCliente.Nome, "Nome"
clRetornoCartaoFidelidade.Add cCliente.Pontuacao, "SaldoAtual"
clRetornoCartaoFidelidade.Add cCliente.cartaofidelidade, "CartaoFidelidade"
clRetornoCartaoFidelidade.Add cCliente.ChaveUnica, "Idunico"
clRetornoCartaoFidelidade.Add 0, "ValorResgate"
clRetornoCartaoFidelidade.Add cDadosDep, "Dependente"
clRetornoCartaoFidelidade.Add cCliente.Senha, "Senha"

Set SetarColecaoRetornoBusca = clRetornoCartaoFidelidade
        
Exit Function
dfkjdkfj:
MsgBox Err.Description
End Function

Function ConsultarDependentes(nCodigoCliente As Double) As ADODB.Recordset
On Error GoTo dfkjdkfj

Dim rstTmpDep As ADODB.Recordset

Set rstTmpDep = getDAO.GerarResultSet("select * from clientes where codigoclienteresp=" & nCodigoCliente)

Set ConsultarDependentes = rstTmpDep

Exit Function
dfkjdkfj:
MsgBox Err.Description
End Function
