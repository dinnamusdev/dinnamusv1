Attribute VB_Name = "biometria_identificacao"
Public Declare Function BioCadastra Lib "biodll.dll" (ByVal ID As Integer) As Integer
Public Declare Function BioValida Lib "biodll.dll" (ByVal ID As Integer) As Integer


Public Function Bio_VerificarTemplateDigital(Optional nCodigo As Integer) As Integer
On Error GoTo skdjskj


Bio_VerificarTemplateDigital = Biometria_Identificar(nCodigo)

Exit Function
skdjskj:
MsgBox Err.Description
End Function

Public Function IdentificarUsuario_bio(Optional nCodigo As Integer, Optional bTrucarMensagem As Boolean) As Integer
On Error GoTo sdkjskd

Dim nRetornoUsuario As Integer

nRetornoUsuario = Bio_VerificarTemplateDigital(nCodigo)
If nRetornoUsuario = 0 Then
   If Not bTrucarMensagem Then
      MsgBox "Digital informada não foi localizada !!!. ", vbExclamation, "Identificação Biométrica"
   End If
Else
    If Not bTrucarMensagem Then
       MsgBox "Digital informada foi localizada. Bom trabalho !!!", vbInformation, "Identificação Biométrica"
    End If
End If


IdentificarUsuario_bio = nRetornoUsuario

Exit Function
sdkjskd:
MsgBox Err.Description
End Function


Public Function CarregarDadosUsuario(nCodigo As Integer, dDaoDinn As DAO_DinnamuS.Conexao) As Collection
On Error GoTo fjdkfjk

Dim clRetorno As New Collection
Dim rstTmp As ADODB.Recordset
Set rstTmp = dDaoDinn.GerarResultSet("select sigla,senha from usuario where codigo=" & nCodigo)

With rstTmp
    If .RecordCount > 0 Then
       clRetorno.Add .Fields("Sigla").Value, "Sigla"
       clRetorno.Add .Fields("Senha").Value, "Senha"
    End If
End With

Set CarregarDadosUsuario = clRetorno
Exit Function
fjdkfjk:
MsgBox Err.Description
End Function



Public Function CarregarDadosVendedor(nCodigo As Integer, dDaoDinn As DAO_DinnamuS.Conexao) As Collection
On Error GoTo fjdkfjk

Dim clRetorno As New Collection
Dim rstTmp As ADODB.Recordset
Set rstTmp = dDaoDinn.GerarResultSet("select senha from vendedor where codigo=" & nCodigo)

With rstTmp
    If .RecordCount > 0 Then
       clRetorno.Add .Fields("Senha").Value, "Senha"
    End If
End With

Set CarregarDadosVendedor = clRetorno
Exit Function
fjdkfjk:
MsgBox Err.Description
End Function



Public Function Biometria_CapturarDigital_Cliente(nCodigoCliente As Double) As Integer
On Error GoTo sdjhsj


 
Biometria_CapturarDigital_Cliente = BioCadastra(nCodigoCliente)
 


Exit Function
sdjhsj:
MsgBox Err.Description

End Function

Public Function Biometria_Identificar(Optional nCodigo As Integer) As Integer
On Error GoTo skjskj



Biometria_Identificar = BioValida(nCodigo)




Exit Function
skjskj:
MsgBox Err.Description

End Function


