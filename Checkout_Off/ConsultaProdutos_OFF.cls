VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ConsultasProdutoOFF"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Private nVendedorIDentificado As Integer
Private nUsuarioIDentificado As Integer
Private bCargarOk As Boolean

Function Msg() As String
         Msg = cMensagem
End Function

Public Function SituacaoEstoque() As Collection
    Set SituacaoEstoque = clDadosEstoque
End Function

Function ConsultarListaProdutos(nLojaConsultada As Integer, cTextoBusca As String, bVendaSemEstoque As Boolean, nTabelaDePreco As Integer, Optional nIG_Chaveunica As Double, Optional nQtEstoqueSolicitada As Currency, Optional nIdNumeroLinha As Double, Optional bCapturarQuantidade As Boolean, Optional bManterFormVisivel As Boolean) As Collection
On Error GoTo kfjdkjfk

If bCargarOk Then
    If InicializaObjetos(nLojaConsultada) Then
        cTextoBusca = TrataTextoBusca(cTextoBusca)
        If Len(Trim(cTextoBusca)) > 0 Then
            cMensagem = ""
            Set clProdutosSelecionadosConsulta = New Collection
            If Trim(cTextoBusca) Like "*#*" And InStr(cTextoBusca, " ") = 0 Then
               If Not LocalizacaoRapidaProduto(cTextoBusca, nLojaConsultada, bVendaSemEstoque, nTabelaDePreco, nIG_Chaveunica, nIdNumeroLinha, nQtEstoqueSolicitada, bManterFormVisivel, bCapturarQuantidade) Then
                  Set pProdutoSelecionado = New Produto
               End If
            Else
               AcionaFormConsulta nLojaConsultada, cTextoBusca, bVendaSemEstoque, nTabelaDePreco, bCapturarQuantidade, bManterFormVisivel
            End If
        Else
            cMensagem = "PRODUTO NÃO LOCALIZADO"
        End If
    End If
End If

Set ConsultarListaProdutos = clProdutosSelecionadosConsulta

Exit Function
kfjdkjfk:
MsgBox Err.Description
End Function
        

Function ConsultarProdutos(dDaoDinnamusPesquisa As DAO_DinnamuS.Conexao, nLojaConsultada As Integer, cTextoBusca As String, bVendaSemEstoque As Boolean, nTabelaDePreco As Integer, Optional nIG_Chaveunica As Double, Optional nQtEstoqueSolicitada As Currency, Optional nIdNumeroLinha As Double) As Produto
On Error GoTo kfjdkjfk

Set dDaoDinnamus = dDaoDinnamusPesquisa

cMensagem = ""


If bCargarOk Then
    If InicializaObjetos(nLojaConsultada) Then
        cTextoBusca = TrataTextoBusca(cTextoBusca)
        If Len(Trim(cTextoBusca)) > 0 Then
            cMensagem = ""
            If Trim(cTextoBusca) Like "*#*" And InStr(cTextoBusca, " ") = 0 Then
               If Not LocalizacaoRapidaProduto(cTextoBusca, nLojaConsultada, bVendaSemEstoque, nTabelaDePreco, nIG_Chaveunica, nIdNumeroLinha, nQtEstoqueSolicitada) Then
                  Set pProdutoSelecionado = New Produto
               End If
            Else
               AcionaFormConsulta nLojaConsultada, cTextoBusca, bVendaSemEstoque, nTabelaDePreco
            End If
        Else
            cMensagem = "PRODUTO NÃO LOCALIZADO"
        End If
    End If
End If

Set ConsultarProdutos = pProdutoSelecionado

Exit Function
kfjdkjfk:
MsgBox Err.Description
End Function
Private Function TrataTextoBusca(cTexto As String) As String
On Error GoTo skdjskdj
    
    
TrataTextoBusca = Replace(Replace(Replace(Replace(cTexto, "'", ""), vbCr, ""), vbLf, ""), Chr(34), "")
    
    
Exit Function
skdjskdj:
    MsgBox Err.Description
End Function



