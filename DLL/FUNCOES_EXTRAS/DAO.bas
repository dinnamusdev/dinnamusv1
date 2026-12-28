Attribute VB_Name = "DAO"
Public dDaoDinnamus As New DAO_DinnamuS.Conexao

Public Function getDao() As DAO_DinnamuS.Conexao
On Error GoTo fkskdsj


If Not dDaoDinnamus.bConexaoOK Then
    dDaoDinnamus.AbrirConexaoUniversal (True)
End If
Set getDao = dDaoDinnamus

Exit Function
fkskdsj:
MsgBox Err.Description
End Function


