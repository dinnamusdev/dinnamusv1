VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "pc_Lote"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Attribute VB_Ext_KEY = "Member0" ,"PedidoCompra_LoteProdutoVO"
Private mvarPedidoCompra_LoteProdutoVO As pc_LoteProdutoVO
 
Public Property Get PedidoCompra_LoteProdutoVO() As pc_LoteProdutoVO
    If mvarPedidoCompra_LoteProdutoVO Is Nothing Then
        Set mvarPedidoCompra_LoteProdutoVO = New pc_LoteProdutoVO
    End If


    Set PedidoCompra_LoteProdutoVO = mvarPedidoCompra_LoteProdutoVO
End Property


Public Property Set PedidoCompra_LoteProdutoVO(vData As pc_LoteProdutoVO)
    Set mvarPedidoCompra_LoteProdutoVO = vData
End Property
Private Sub Class_Terminate()
    Set mvarPedidoCompra_LoteProdutoVO = Nothing
End Sub

Public Function PedidoCompra_IncluirLoteProduto(pclPedidoCompraLote As pc_LoteProdutoVO) As Boolean
On Error GoTo skdjskj
Dim bRetorno As Boolean

dDaoDinnamus.AbrirConexaoUniversal

bRetorno = PedidoCompra_IncluirLoteProduto_ACAO(pclPedidoCompraLote)

dDaoDinnamus.FechaConexaoUniversal bRetorno

PedidoCompra_IncluirLoteProduto = bRetorno

Exit Function
skdjskj:
MsgBox Err.Description
End Function

Private Function PedidoCompra_IncluirLoteProduto_ACAO(pclPedidoCompraLote As pc_LoteProdutoVO) As Boolean
On Error GoTo skdjskj
 

If Not PedidoCompra_IncluirLoteProduto_SQL(pclPedidoCompraLote) Then Exit Function

If Not PedidoCompra_IncluirLoteProduto_DefinirLoteItensped_SQL(pclPedidoCompraLote) Then Exit Function

PedidoCompra_IncluirLoteProduto_ACAO = True


Exit Function
skdjskj:
MsgBox Err.Description
End Function

Private Function PedidoCompra_IncluirLoteProduto_SQL(pclPedidoCompraLote As pc_LoteProdutoVO) As Boolean
On Error GoTo skdjskj

PedidoCompra_IncluirLoteProduto_SQL = dDaoDinnamus.ExecutaSQL("insert into Itensped_lote(idProduto,idLote,QtLoteProduto) values " & _
                    "(" & pclPedidoCompraLote.idProduto & ",'" & pclPedidoCompraLote.idLote & "'," & Replace(pclPedidoCompraLote.QtLoteProduto, ",", ".") & ")")

 

Exit Function
skdjskj:
MsgBox Err.Description
End Function
Private Function PedidoCompra_IncluirLoteProduto_DefinirLoteItensped_SQL(pclPedidoCompraLote As pc_LoteProdutoVO) As Boolean
On Error GoTo skdjskj

PedidoCompra_IncluirLoteProduto_DefinirLoteItensped_SQL = _
dDaoDinnamus.ExecutaSQL("update itensped set idLote='" & pclPedidoCompraLote.idLote & "' where idunico=" & pclPedidoCompraLote.idProduto)
 

 

Exit Function
skdjskj:
MsgBox Err.Description
End Function

Public Function PedidoCompra_RemoverLoteProduto(pclPedidoCompraLote As pc_LoteProdutoVO) As Boolean
On Error GoTo skdjskj
Dim bRetorno As Boolean

dDaoDinnamus.AbrirConexaoUniversal

bRetorno = PedidoCompra_RemoverLoteProduto_ACAO(pclPedidoCompraLote)

dDaoDinnamus.FechaConexaoUniversal bRetorno

PedidoCompra_RemoverLoteProduto = bRetorno

Exit Function
skdjskj:
MsgBox Err.Description
End Function

Private Function PedidoCompra_RemoverLoteProduto_ACAO(pclPedidoCompraLote As pc_LoteProdutoVO) As Boolean
On Error GoTo skdjskj
 
PedidoCompra_RemoverLoteProduto_ACAO = PedidoCompra_RemoverLoteProduto_SQL(pclPedidoCompraLote)

Exit Function
skdjskj:
MsgBox Err.Description
End Function

Private Function PedidoCompra_RemoverLoteProduto_SQL(pclPedidoCompraLote As pc_LoteProdutoVO) As Boolean
On Error GoTo skdjskj

PedidoCompra_RemoverLoteProduto_SQL = dDaoDinnamus.ExecutaSQL("delete from itensped_lote where idlote='" & pclPedidoCompraLote.idLote & "' and idProduto=" & pclPedidoCompraLote.idProduto)

Exit Function
skdjskj:
MsgBox Err.Description
End Function





