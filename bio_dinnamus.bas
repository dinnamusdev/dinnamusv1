Attribute VB_Name = "bio_din"
'Private bBioMetria As New Biometria_DinnamuS.Biometria

Public Function Bio_CapturarDigital(Optional nCodigoPessoa As Double) As Integer
On Error GoTo skdjsdk


'Bio_CapturarDigital = bBioMetria.Biometria_CapturarDigital_Cliente(nCodigoPessoa)


Exit Function
skdjsdk:
MsgBox Err.Description
End Function

Public Function Bio_VerificarDigital(Optional nCodigo As Double) As Boolean
On Error GoTo kdjskdj

If get_DaoCadastro.GerarResultSet("select 1 from Templates where Codigo='" & nCodigo & "'").RecordCount > 0 Then
   Bio_VerificarDigital = True
End If

Exit Function
kdjskdj:
MsgBox Err.Description
End Function
