Attribute VB_Name = "Module1"
Private dDao As DAO_DinnamuS.Conexao

Function DaoCNX() As DAO_DinnamuS.Conexao
On Error GoTo sjfskj

If dDao Is Nothing Then
   Set dDao = New DAO_DinnamuS.Conexao
   dDao.AbrirConexaoUniversal True
End If

Set DaoCNX = dDao

Exit Function
sjfskj:
MsgBox Err.Description
End Function
