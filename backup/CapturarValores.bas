Attribute VB_Name = "Cap_Valores"
Private maCapturarValores As New CapturaValores

Public Function CapturarValores_Codigo(cMensagemTopo As String, nPosLeft As Long, nPosTop As Long) As Long
On Error GoTo kdjskj

Dim clRetorno As Collection

If Not maCapturarValores.Iniciar(cMensagemTopo, nPosTop, nPosLeft) Then Exit Function

If Not maCapturarValores.AddCampo("Codigo....:", "", "", "0", eValor) Then Exit Function

Set clRetorno = maCapturarValores.Exibir()

If clRetorno.Count > 0 Then
   CapturarValores_Codigo = clRetorno(1)
Else
   CapturarValores_Codigo = -2
End If

Exit Function
kdjskj:
MsgBox Err.Description
End Function

Public Function CapturarValores_Sequencial(cMensagemTopo As String, nPosTop As Long, nPosLeft As Long, Optional nIndiceSequenciamento As Long) As Collection
On Error GoTo kdjskj

If Not maCapturarValores.Iniciar(cMensagemTopo, nPosTop, nPosLeft) Then Exit Function

If Not maCapturarValores.AddCampo("Sequencia.:", "", "", "0", eValor) Then Exit Function

If Not maCapturarValores.AddCampo("/", "", "", CStr(nIndiceSequenciamento), eValor) Then Exit Function

Set CapturarValores_Sequencial = maCapturarValores.Exibir()

Exit Function
kdjskj:
MsgBox Err.Description
End Function


Public Function CapturarValores_Preco(cMensagemTopo As String, nPosTop As Long, nPosLeft As Long, nValorAtual As Currency) As Collection
On Error GoTo kdjskj

If Not maCapturarValores.Iniciar(cMensagemTopo, nPosTop, nPosLeft) Then Exit Function

If Not maCapturarValores.AddCampo("Valor.:", "", "###,##0.00", CStr(nValorAtual), eValor) Then Exit Function

Set CapturarValores_Preco = maCapturarValores.Exibir()

Exit Function
kdjskj:
MsgBox Err.Description
End Function


