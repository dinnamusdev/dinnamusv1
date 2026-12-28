VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "MetodosDeNegocio"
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

Function ConsultarListaProdutos(nLojaConsultada As Integer, cTextoBusca As String, bVendaSemEstoque As Boolean, nTabelaDePreco As Integer, Optional nIG_Chaveunica As Double, Optional nQtEstoqueSolicitada As Currency, Optional nIdNumeroLinha As Double, Optional bCapturarQuantidade As Boolean, Optional bManterFormVisivel As Boolean, Optional nCodigoFilialVenda As Integer, Optional nUsuario As Double, Optional nVendedor As Double) As Collection
On Error GoTo kfjdkjfk

bBuscaInicial = True

nUsuarioAtual = nUsuario

nVendedorAtual = nVendedor


BIgnorarVerificacaoProdutoEstoqueBloq = True

If bCargarOk Then
    
    If InicializaObjetos(nLojaConsultada) Then
        cTextoBusca = TrataTextoBusca(cTextoBusca)
        If Len(Trim(cTextoBusca)) > 0 Then
            
            cMensagem = ""
            
            If Trim(cTextoBusca) = "%" Then
               
                
                 AcionaFormConsulta nLojaConsultada, "", bVendaSemEstoque, nTabelaDePreco, bCapturarQuantidade, bManterFormVisivel, nCodigoFilialVenda
            
            Else
                Set clProdutosSelecionadosConsulta = New Collection
                
                If Trim(cTextoBusca) Like "*#*" And InStr(cTextoBusca, " ") = 0 Then
                   If Not LocalizacaoRapidaProduto(cTextoBusca, nLojaConsultada, bVendaSemEstoque, nTabelaDePreco, nIG_Chaveunica, nIdNumeroLinha, nQtEstoqueSolicitada, bManterFormVisivel, bCapturarQuantidade, nCodigoFilialVenda) Then
                      Set pProdutoSelecionado = New Produto
                   End If
                Else
                   SendKeys "{enter}"
                   AcionaFormConsulta nLojaConsultada, cTextoBusca, bVendaSemEstoque, nTabelaDePreco, bCapturarQuantidade, bManterFormVisivel, nCodigoFilialVenda
                End If
            End If
        Else
            cMensagem = "PRODUTO NÃO LOCALIZADO"
        End If
    End If
End If
BIgnorarVerificacaoProdutoEstoqueBloq = False

Set ConsultarListaProdutos = clProdutosSelecionadosConsulta

Exit Function
kfjdkjfk:
MsgBox Err.Description
End Function
        


Function ConsultarProdutos(nLojaConsultada As Integer, cTextoBusca As String, bVendaSemEstoque As Boolean, nTabelaDePreco As Integer, Optional nIG_Chaveunica As Double, Optional nQtEstoqueSolicitada As Currency, Optional nIdNumeroLinha As Double, Optional nCodigoFilial As Integer, Optional nUsuario As Double, Optional nVendedor As Double, Optional IgnorarVerificacaoProdutoEstoqueBloq As Boolean) As Produto
On Error GoTo kfjdkjfk

bBuscaInicial = True

nUsuarioAtual = nUsuario

nVendedorAtual = nVendedor

BIgnorarVerificacaoProdutoEstoqueBloq = IgnorarVerificacaoProdutoEstoqueBloq

bBuscaInicial = True
If bCargarOk Then
    If InicializaObjetos(nLojaConsultada) Then
        cTextoBusca = TrataTextoBusca(cTextoBusca)
        If Len(Trim(cTextoBusca)) > 0 Then
            cMensagem = ""
            
             
            If Trim(cTextoBusca) = "%" Then
                
               AcionaFormConsulta nLojaConsultada, "", bVendaSemEstoque, nTabelaDePreco, , , nCodigoFilial
            
            Else
                If Trim(cTextoBusca) Like "*#*" And InStr(cTextoBusca, " ") = 0 Then
                   If Not LocalizacaoRapidaProduto(cTextoBusca, nLojaConsultada, bVendaSemEstoque, nTabelaDePreco, nIG_Chaveunica, nIdNumeroLinha, nQtEstoqueSolicitada, , , nCodigoFilial) Then
                      Set pProdutoSelecionado = New Produto
                   End If
                Else
                    SendKeys "{enter}"
                   AcionaFormConsulta nLojaConsultada, cTextoBusca, bVendaSemEstoque, nTabelaDePreco, , , nCodigoFilial
                End If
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


Private Sub Class_Initialize()
On Error GoTo skdjskj
     
    
    dDaoDinnamus.AbrirConexaoUniversal True
    cMensagem = ""
    bCargarOk = True
    
    

Exit Sub
skdjskj:
MsgBox Err.Description
End Sub


Private Sub Class_Terminate()
On Error GoTo skjdskdjk
    
    dDaoDinnamus.FechaConexaoUniversal , True
    
    Set dDaoDinnamus = Nothing
    
Exit Sub
skjdskdjk:
MsgBox Err.Description
End Sub

Public Function IdentificarUsuarioDinnamuS(Optional cMensagemFormId As String) As Integer
On Error GoTo kjksdjks

nUsuarioIDentificado = 0
frmIdentificarUsuario.lblMsgForm = cMensagemFormId
frmIdentificarUsuario.Show 1
IdentificarUsuarioDinnamuS = frmIdentificarUsuario.nUsuarioIdForm

Exit Function
kjksdjks:
MsgBox Err.Description

End Function

Public Function IdentificarVendedorDinnamuS(nCodigoVendedor As Double, Optional cMensagemFormId As String) As Integer
On Error GoTo kjksdjks

nVendedorIDentificado = 0
frmIdentificarVendedor.sigla = nCodigoVendedor
frmIdentificarVendedor.lblMsgForm = cMensagemFormId
frmIdentificarVendedor.Show 1
IdentificarVendedorDinnamuS = frmIdentificarVendedor.nUsuarioIdForm

Exit Function
kjksdjks:
MsgBox Err.Description

End Function

Function ConsultarProdutosSemForm(nLojaConsultada As Integer, cTextoBusca As String, bVendaSemEstoque As Boolean, nTabelaDePreco As Integer, Optional nIG_Chaveunica As Double, Optional nQtEstoqueSolicitada As Currency, Optional nIdNumeroLinha As Double, Optional nCodigoFilial As Integer, Optional bNaoExibirForm As Boolean) As Produto
On Error GoTo kfjdkjfk

If bCargarOk Then
    BIgnorarVerificacaoProdutoEstoqueBloq = True
    If InicializaObjetos(nLojaConsultada) Then
        cTextoBusca = TrataTextoBusca(cTextoBusca)
        If Len(Trim(cTextoBusca)) > 0 Then
            cMensagem = ""
            If Trim(cTextoBusca) Like "*#*" And InStr(cTextoBusca, " ") = 0 Then
               If Not LocalizacaoRapidaProduto(cTextoBusca, nLojaConsultada, bVendaSemEstoque, nTabelaDePreco, nIG_Chaveunica, nIdNumeroLinha, nQtEstoqueSolicitada, , , nCodigoFilial, bNaoExibirForm) Then
                  Set pProdutoSelecionado = New Produto
               End If
            Else
               AcionaFormConsulta nLojaConsultada, cTextoBusca, bVendaSemEstoque, nTabelaDePreco, , , nCodigoFilial
            End If
        Else
            cMensagem = "PRODUTO NÃO LOCALIZADO"
        End If
    End If
End If

Set ConsultarProdutosSemForm = pProdutoSelecionado

Exit Function
kfjdkjfk:
MsgBox Err.Description
End Function

