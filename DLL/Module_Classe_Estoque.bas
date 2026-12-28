Attribute VB_Name = "Module2"

Public Function Atendimento_RetornaNomeMovimentacao(nCodigoMov As Integer) As Variant
On Error GoTo DKFJDKJ

Dim cStringSQL As String

cStringSQL = "select tipo + '_' + descricao as mov from tipomovestoque where codigo=" & nCodigoMov

Atendimento_RetornaNomeMovimentacao = Split(dDaoDinnamuS.GerarResultSet(cStringSQL)!mov, "_")

Exit Function
DKFJDKJ:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_RetornaNomeMovimentacao", vbInformation
 

End Function
Public Function Atendimento_VerificarMovimentacao_SQL(tmeTipoMovimentacaoEstoque As clTipoMovimentacaoEstoque) As clTipoMovimentacaoEstoque
Dim cStringSQL As String
 
cStringSQL = "select 1 from tipomovEstoque where codigo=" & tmeTipoMovimentacaoEstoque.codigo & " and descricao='" & tmeTipoMovimentacaoEstoque.nome & "' and tipo='" & tmeTipoMovimentacaoEstoque.TIPO & "'"
If dDaoDinnamuS.GerarResultSet(cStringSQL).RecordCount = 0 Then
   tmeTipoMovimentacaoEstoque.codigo = 0
End If
Set Atendimento_VerificarMovimentacao_SQL = tmeTipoMovimentacaoEstoque

Exit Function
DKFJDKJ:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_VerificarMovimentacao_SQL", vbInformation
 


End Function
Public Function ExecutaSQLRetornaRecordset(cString As String, cnConnection As ADODB.Connection) As ADODB.Recordset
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

Public Function Atendimento_BaixaEstoque(nCodigoProduto As Long, nEstoque As Currency, cTipoMovimentacao As String) As Boolean
On Error GoTo sdhsdhsj

Dim cStringSQL As String
Dim nEstoqueAtual As Currency
Dim nNovoEstoque As Currency
Dim tmp_recordset As ADODB.Recordset

cStringSQL = "select estoqueinicial  from itensgradeproduto where chaveunica=" & nCodigoProduto

Set tmp_recordset = dDaoDinnamuS.GerarResultSet(cStringSQL)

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

If Not dDaoDinnamuS.ExecutaSQL(cStringSQL) Then Exit Function

Atendimento_BaixaEstoque = True

Exit Function
sdhsdhsj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_ItensMovEstoque", vbInformation
 
End Function

Public Function Atendimento_BaixaEstoque_Filial(nCodigoProduto As Long, nEstoque As Currency, cTipoMovimentacao As String, nFilial As Integer, nLoja As Integer) As Boolean
On Error GoTo sdhsdhsj

Dim cStringSQL As String
Dim nEstoqueAtual As Currency
Dim nNovoEstoque As Currency
Dim tmp_recordset As ADODB.Recordset

cStringSQL = "select estoque from EstoqueFilial where CodigoProduto=" & nCodigoProduto & " and CodigoFilial=" & nFilial & " and CodigoLoja=" & nLoja

Set tmp_recordset = dDaoDinnamuS.GerarResultSet(cStringSQL)
If tmp_recordset.RecordCount > 0 Then
    With tmp_recordset
    
        If IsNull(!Estoque) Then
            nNovoEstoque = nEstoque * IIf(cTipoMovimentacao = "S", -1, 1)
        Else
            If cTipoMovimentacao = "S" Then
               nNovoEstoque = !Estoque - nEstoque
            Else
               nNovoEstoque = !Estoque + nEstoque
            End If
        End If
    End With
    
    cStringSQL = "update EstoqueFilial set estoque =" & Replace(CStr(nNovoEstoque), ",", ".") & " where CodigoProduto=" & nCodigoProduto & " and CodigoFilial=" & nFilial & " and CodigoLoja=" & nLoja
    
    If Not dDaoDinnamuS.ExecutaSQL(cStringSQL) Then Exit Function
    
End If

Atendimento_BaixaEstoque_Filial = True

Exit Function
sdhsdhsj:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_BaixaEstoque_Filial", vbInformation
 
End Function
Public Function VerificarExistemProdutos_ComTrocadosNormal(nCodigoVenda As Long) As Boolean
On Error GoTo dksdksjk

If dDaoDinnamuS.GerarResultSet("select 1 from itensdevolvidos id " & _
                              "where   CodigoUsuarioAutorizouTroca is null and id.codigo=" & nCodigoVenda & " and ltrim(rtrim(id.nomemov))='NORMAL'").RecordCount > 0 Then
    VerificarExistemProdutos_ComTrocadosNormal = True
End If
     
Exit Function
dksdksjk:
MsgBox Err.Description
       
End Function
Public Function VerificarExistemProdutos_ComTrocadosComDefeito(nCodigoVenda As Long) As Boolean
On Error GoTo dksdksjk

If dDaoDinnamuS.GerarResultSet("select 1 from itensdevolvidos id " & _
                              "where  CodigoUsuarioAutorizouTroca is null and  id.codigo=" & nCodigoVenda & " and ltrim(rtrim(id.nomemov))='DEFEITO'").RecordCount > 0 Then
    VerificarExistemProdutos_ComTrocadosComDefeito = True
End If
     
Exit Function
dksdksjk:
MsgBox Err.Description
       
End Function
Public Function Atendimento_MovimentaEstoque_BaixaEstoqueLote(rstItens As ADODB.Recordset) As Boolean
On Error GoTo dsdjsj
With rstItens
     If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
                    If Not IsNull(!idLote) Then
                       If Not Atendimento_MovimentaEstoque_LoteProduto(!codprod, !idLote, !quantidade, "-") Then Exit Function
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


Public Function Atendimento_MovimentaEstoque_LoteProduto(nIdProduto As Long, cIdLote As String, nQuantidade As Currency, cTipo As String) As Boolean
On Error GoTo dsdjsj

Atendimento_MovimentaEstoque_LoteProduto = dDaoDinnamuS.ExecutaSQL("update itensgradeproduto_lotes set qtUnidadeProduto=qtUnidadeProduto " & cTipo & Replace(CStr(nQuantidade), ",", ".") & " where idProduto=" & nIdProduto & " and idLote='" & cIdLote & "'")

Exit Function
dsdjsj:
MsgBox Err.Description
End Function
Public Function Atendimento_RegistraItensMovEstoque(nCodigoMovimentacao As Long, nCodigoProduto As Long, cCodMov As String, cNomeMovimentacao As String, cTipoMov As String, dData As Date, nQuantidade As Currency, nLoja As Integer, Optional cIdLote As String) As Boolean
On Error GoTo dkjfdkjfkd

Dim cStringSQL As String
  
 cStringSQL = "insert into ItensMovEstoque (codigo,codprod,codmov,nomemov,tipomov,data,quantidade,loja,idLote) values ( " & _
             nCodigoMovimentacao & "," & nCodigoProduto & ",'" & cCodMov & "','" & cNomeMovimentacao & "','" & cTipoMov & "'," & _
             "'" & Format(dData, "mm/dd/yy") & "'," & Replace(nQuantidade, ",", ".") & "," & nLoja & ",'" & cIdLote & "')"



Atendimento_RegistraItensMovEstoque = dDaoDinnamuS.ExecutaSQL(cStringSQL)


Exit Function
dkjfdkjfkd:
MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_ItensMovEstoque", vbInformation

End Function


Public Function Atendimento_CriaDetalheMovimentacao(nCodigoMovimentacao As Integer, nCodigoTransferencias As Long, nLojaRec As Integer, Optional bTransferencia As Boolean, Optional nTipo As Integer, Optional nFilial As Integer) As Long
On Error GoTo dfkdjfkdj
Dim nCodigoMovimentacaoRetorno As Long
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
End If

cStringSQL = "insert into dadosmoviestoque (feito,codmov,tipomov,nomemov,loja,data," & cCampoIdMov & ",codigofilial) " & _
                  "values ('S'," & nCodigoMovimentacao & ",'" & aRetonoDadosTipoMov(0) & "','" & aRetonoDadosTipoMov(1) & _
                  "'," & nLojaRec & ",'" & Format(Date, "mm/dd/yy") & "'," & nCodigoTransferencias & "," & nFilial & ")"

If Not dDaoDinnamuS.ExecutaSQL(cStringSQL) Then Exit Function

cStringSQL = "select top 1 codigo from dadosmoviestoque where " & cCampoIdMov & "=" & nCodigoTransferencias & " and codmov=" & nCodigoMovimentacao & " order by codigo desc"

Atendimento_CriaDetalheMovimentacao = dDaoDinnamuS.GerarResultSet(cStringSQL)!codigo

Exit Function
dfkdjfkdj:

MsgBox UCase("Informe esta mensagem ao SUPORTE DINNAMUS") & Repli(vbCrLf, 4) & Err.Description & Repli(vbCrLf, 2) & cStringSQL & Repli(vbCrLf, 4) & "Atendimento_CriaDetalheMovimentacao", vbInformation
 
End Function


Public Function Repli(ByVal cLetra As String, ByVal nVezes As Integer) As String
On Error GoTo kjskdj

Repli = String(nVezes, cLetra)

Exit Function
kjskdj:
MsgBox Err.Description
End Function


Public Function Finalizar() As Boolean
On Error GoTo dfkjsdkjs

Finalizar = dDaoDinnamuS.FechaConexaoUniversal(, True)

Exit Function
dfkjsdkjs:
MsgBox Err.Description

End Function



Public Function CopiarConexao(dDao As DAO_DinnamuS.Conexao) As DAO_DinnamuS.Conexao
On Error GoTo skdjsk

Dim pb As New PropertyBag

pb.WriteProperty "Copia", dDao

Set CopiarConexao = pb.ReadProperty("Copia")
   
    
Exit Function
skdjsk:
MsgBox Err.Description
End Function



