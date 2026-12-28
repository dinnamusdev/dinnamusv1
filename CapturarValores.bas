Attribute VB_Name = "Cap_Valores"
Private maCapturarValores As New CapturaValores

Public Function CapturarValores_Codigo(cMensagemTopo As String, nPosLeft As Double, nPosTop As Double) As Double
On Error GoTo kdjskj

Dim clRetorno As Collection

If Not maCapturarValores.Iniciar(cMensagemTopo, CDbl(nPosTop), CDbl(nPosLeft)) Then Exit Function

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

Public Function CapturarValores_Sequencial(cMensagemTopo As String, nPosTop As Double, nPosLeft As Double, Optional nIndiceSequenciamento As Double) As Collection
On Error GoTo kdjskj

If Not maCapturarValores.Iniciar(cMensagemTopo, CDbl(nPosTop), CDbl(nPosLeft)) Then Exit Function

If Not maCapturarValores.AddCampo("Sequencia.:", "", "", "0", eValor) Then Exit Function

If Not maCapturarValores.AddCampo("/", "", "", CStr(nIndiceSequenciamento), eValor) Then Exit Function

Set CapturarValores_Sequencial = maCapturarValores.Exibir()

Exit Function
kdjskj:
MsgBox Err.Description
End Function


Public Function CapturarValores_Preco(cMensagemTopo As String, nPosTop As Double, nPosLeft As Double, nValorAtual As Currency, Mascara As String) As Collection
On Error GoTo kdjskj

If Not maCapturarValores.Iniciar(cMensagemTopo, CDbl(nPosTop), CDbl(nPosLeft)) Then Exit Function

If Trim(Mascara) = "" Then
   Mascara = "###,##0.00"
Else
   Mascara = "###,##0." & String(CInt(Mascara), "0")
End If
   

If Not maCapturarValores.AddCampo("Valor.:", "", Mascara, CStr(nValorAtual), eValor) Then Exit Function

Set CapturarValores_Preco = maCapturarValores.Exibir()

Exit Function
kdjskj:
MsgBox Err.Description
End Function


