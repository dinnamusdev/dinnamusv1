VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "EstoqueDinnamuS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True

Public Function Iniciar(d_DaoDinnamuS As DAO_DinnamuS.Conexao) As Boolean
On Error GoTo skdfjskj

If Not d_DaoDinnamuS Is Nothing Then
   Set dDaoDinnamuS = d_DaoDinnamuS
End If

Iniciar = True

Exit Function
skdfjskj:
MsgBox Err.Description
End Function

Public Function BaixaEstoque(cParametroAntigo As String, rstItemsABaixar As ADODB.Recordset, nCodigoVenda As Long, nCodigoMovimentacao As Integer, cNomeMovimentacao As String, cTipoMovimentacao As String, nLoja As Integer, Optional bTransferencia As Boolean, Optional nCodigoMov As Long, Optional nTipo As Integer, Optional nFilial As Integer, Optional bTroca As Boolean) As Boolean
On Error GoTo Erro
'nTipo=0 - Venda
'nTipo=1 - Transferencia
'nTipo=2 - Compra
Dim bInserirItens As Boolean
Dim nCodigoProduto As Long
Dim nQuantidade As Currency

Dim nCodigoMovSaidaTrocaProdutoComDefeito As Long
If bTransferencia Then nTipo = 1

If nCodigoMov = 0 Then
   nCodigoMov = Atendimento_CriaDetalheMovimentacao(nCodigoMovimentacao, nCodigoVenda, nLoja, bTransferencia, nTipo, nFilial)
   bInserirItens = True
   If bTroca Then
     If VerificarExistemProdutos_ComTrocadosComDefeito(nCodigoVenda) Then
        
        Dim tmeTipoMov As New clTipoMovimentacaoEstoque
        With tmeTipoMov
            .codigo = 4
            .nome = "Ajusta de Saida"
            .TIPO = "S"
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


With rstItemsABaixar
    If .RecordCount > 0 Then
        .MoveFirst
        While Not .EOF
            
            nCodigoProduto = !codprod
            nQuantidade = !quantidade
            If bInserirItens Then
               If Not Atendimento_RegistraItensMovEstoque(nCodigoMov, nCodigoProduto, CStr(nCodigoMovimentacao), cNomeMovimentacao, cTipoMovimentacao, Date, nQuantidade, nLoja, IIf(Not IsNull(!idLote), !idLote, "")) Then
                  Exit Function
               End If
               If bTroca Then
                  If nCodigoMovSaidaTrocaProdutoComDefeito > 0 Then
                     If UCase(Trim(IIf(IsNull(!nomemov), "", !nomemov))) = "DEFEITO" Then
                        If Not Atendimento_RegistraItensMovEstoque(nCodigoMovSaidaTrocaProdutoComDefeito, nCodigoProduto, "4", "Ajuste de Saída", "S", Date, nQuantidade, nLoja, IIf(Not IsNull(!idLote), !idLote, "")) Then
                           Exit Function
                        End If
                     End If
                  End If
               End If

            End If
            If Not Atendimento_BaixaEstoque(nCodigoProduto, nQuantidade, cTipoMovimentacao) Then
               Exit Function
            End If
            If nFilial > 0 Then
               If Not Atendimento_BaixaEstoque_Filial(nCodigoProduto, nQuantidade, cTipoMovimentacao, nFilial, nLoja) Then Exit Function
            End If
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

            .MoveNext
        Wend
    Else
       bRetornoBaixa = False
    End If
End With




If dDaoDinnamuS.GetObjetoConexao.Errors.Count > 0 Then Exit Function
 
BaixaEstoque = True

 
Exit Function
Erro:
MsgBox "Nao foi possivel realizar a movimentação de Estoque ." & vbCrLf & vbCrLf & Err.Description, vbCritical, "Automação DinnamuS"
Resume Next

End Function



Function Atendimento_MovimentaEstoque_BaixaEstoqueLote(rstItens As ADODB.Recordset) As Boolean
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



